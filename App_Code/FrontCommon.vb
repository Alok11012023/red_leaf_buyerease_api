Imports C1.Web.UI.Controls.C1Menu
Imports System.Collections.Generic
Imports System.IO
Imports System.Web
Namespace BuyerEaseBH

    Public Class FrontCommon
        Inherits System.Web.UI.Page
        Implements IReadOnlySessionState

        Private CommonFxn As CommonLayer.Common
        Private DicCapFxn As DictionaryCaption
        Private RepFxn As ReportFxn
        Public ExMessageString As String
        Private MessageString As String
        Private intDtFormat As Integer

        Public Enum ShowMode
            None = 0
            OnMouseOver = 1
            Always = 2
        End Enum

        Public Enum InputType
            Int = 0
            Numeric = 1
            Varchar = 2
        End Enum

#Region " Base Class Functions - Overridden "
        Public Sub New(ByVal objCommon As CommonLayer.Common, Optional ByVal objDic As DictionaryCaption = Nothing)
            CommonFxn = objCommon
            DicCapFxn = objDic
            InitIcon()
            intDtFormat = IIf(CommonFxn.User.UserPreferences.Item("DateFormat") = 2, 2, 1)
        End Sub

#End Region

#Region " Collection Codes "
        Public Sub SetCollection(ByRef colAny As Collection, ByVal strFieldValue As String, ByVal strFieldName As String)
            Try
                colAny.Remove(strFieldName)
            Catch ex As Exception
            End Try
            colAny.Add(strFieldValue, strFieldName)
        End Sub
        Public Sub SetCollDate(ByRef CollWithDate As Collection, ByVal strFieldName As String, ByVal iDtFormat As Int16)
            Dim strDt As String
            strDt = CommonFxn.DateCheck.DateToString(CollWithDate.Item(strFieldName), iDtFormat)
            SetCollection(CollWithDate, strDt, strFieldName)
        End Sub
        Public Function GetCollection(ByRef colAny As Collection, ByVal strFieldName As String) As String
            Try
                GetCollection = colAny.Item(strFieldName)
            Catch ex As Exception
                GetCollection = ""
            End Try
        End Function
        Public Function String2Dictionary(ByVal sString As String) As Dictionary(Of String, String)
            Dim arrStr(), arrStr1() As String
            Dim aDict As New Dictionary(Of String, String)()
            If Trim(sString) = "" Then Return aDict

            arrStr = sString.Split(Chr(27))
            For i As Integer = 0 To arrStr.Length - 1
                arrStr1 = arrStr(i).Split(Chr(29))
                If arrStr1.Length > 1 AndAlso Trim(arrStr1(1)) <> "" Then
                    aDict.Add(arrStr1(0).Trim(), arrStr1(1).Trim())
                End If
            Next
            Return aDict
        End Function
#End Region

#Region " Load Image "
        Public Function LoadImage(ByVal lcFilename As String, Optional ByVal lnWidth As Integer = 144, Optional ByVal lnHeight As Integer = 144, Optional ByVal lcTempFilename As String = "", Optional ByVal isOrignal As Boolean = False) As Byte()
            Dim bmp As System.Drawing.Bitmap
            If Not isOrignal Then
                bmp = CreateBitmap(lcFilename, lnWidth, lnHeight)
            Else : bmp = New System.Drawing.Bitmap(lcFilename)
            End If

            If lcTempFilename = "" Then
                lcFilename = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationOutput) & "temp.jpg"
            Else : lcFilename = lcTempFilename
            End If

            Try
                bmp.Save(lcFilename, System.Drawing.Imaging.ImageFormat.Jpeg)
                bmp.Dispose()
            Catch ex As Exception

            End Try

            Dim fs As New IO.FileStream(lcFilename, IO.FileMode.Open, IO.FileAccess.Read)
            Dim br As New IO.BinaryReader(fs)
            LoadImage = br.ReadBytes(br.BaseStream.Length)
            br.Close()
            fs.Close()
            br = Nothing
            fs = Nothing
        End Function
        Public Function CreateBitmap(ByVal lcFilename As String, ByVal lnWidth As Integer, ByVal lnHeight As Integer) As System.Drawing.Bitmap
            Dim bmpOut As System.Drawing.Bitmap
            Dim g As System.Drawing.Graphics
            Dim lnRatio, lnTemp As Decimal
            Dim lnNewWidth, lnNewHeight As Integer
            Dim loBMP As System.Drawing.Bitmap
            Dim loFormat As System.Drawing.Imaging.ImageFormat

            On Error GoTo errFlg
            loBMP = New System.Drawing.Bitmap(lcFilename)
            loFormat = loBMP.RawFormat

            'If loBMP.Width > loBMP.Height Then
            If (loBMP.Width / loBMP.Height) > (lnWidth / lnHeight) Then
                lnRatio = lnWidth / loBMP.Width
                lnNewWidth = lnWidth
                lnTemp = loBMP.Height * lnRatio
                lnNewHeight = lnTemp
            Else
                lnRatio = lnHeight / loBMP.Height
                lnNewHeight = lnHeight
                lnTemp = loBMP.Width * lnRatio
                lnNewWidth = lnTemp
            End If
            'End If

            bmpOut = New System.Drawing.Bitmap(lnNewWidth, lnNewHeight)
            g = System.Drawing.Graphics.FromImage(bmpOut)
            g.InterpolationMode = System.Drawing.Drawing2D.InterpolationMode.HighQualityBicubic
            g.FillRectangle(System.Drawing.Brushes.White, 0, 0, lnNewWidth, lnNewHeight)
            g.DrawImage(loBMP, 0, 0, lnNewWidth, lnNewHeight)
            loBMP.Dispose()
            Return (bmpOut)
            Exit Function
errFlg:
        End Function
#End Region

#Region " Object level Code "
        Private Function StringListToDataTable(ByVal sStringList As String) As DataTable
            Dim j As Integer
            Dim cboArr(), cboItem() As String
            Dim dtc As New DataTable()

            dtc.Columns.Add("DisplayMember")
            dtc.Columns.Add("ValueMember")

            cboArr = sStringList.Split("|")
            For j = 0 To cboArr.Length - 1
                cboItem = cboArr(j).ToString().Split("~")
                If (cboItem.Length > 1) Then
                    dtc.Rows.Add(cboItem(0), cboItem(1))
                Else
                    dtc.Rows.Add(cboItem(0), j.ToString())
                End If
            Next
            dtc.AcceptChanges()
            Return dtc
        End Function

        Public Sub FillRadioList(ByVal rdl As RadioButtonList, ByVal sFillString As String, ByVal jsOnClick As String)
            Dim i As Integer

            rdl.DataSource = StringListToDataTable(sFillString)
            rdl.DataValueField = "ValueMember"
            rdl.DataTextField = "DisplayMember"
            rdl.DataBind()

            For i = 0 To rdl.Items.Count - 1
                rdl.Items(i).Attributes.Add("onclick", jsOnClick)
            Next
        End Sub
        Public Sub FillCheckBoxList(ByVal chkl As CheckBoxList, ByVal sFillString As String)
            chkl.DataSource = StringListToDataTable(sFillString)
            chkl.DataValueField = "ValueMember"
            chkl.DataTextField = "DisplayMember"
            chkl.DataBind()

        End Sub
        Public Sub Add2DropDown(ByVal cboObj As DropDownList, ByVal strText As String, ByVal strValue As String)
            Dim litem As ListItem
            litem = New ListItem
            litem.Text = strText
            litem.Value = strValue
            cboObj.Items.Add(litem)
        End Sub
        Public Sub FillDropDown(ByVal cboObj As DropDownList, ByVal dtCboVal As DataTable, Optional ByVal DsCol As Int16 = 1, Optional ByVal CaptionString As String = "", Optional ByVal strWhere As String = "")
            Dim intLoop As Integer
            cboObj.Items.Clear()
            For intLoop = 0 To dtCboVal.Rows.Count - 1
                If strWhere = "302015000" Then
                    Add2DropDown(cboObj, dtCboVal.Rows(intLoop).Item(DsCol), dtCboVal.Rows(intLoop).Item(IIf(DsCol = 1, 0, 1)))
                Else
                    If Trim(CaptionString) <> "" Then
                        Add2DropDown(cboObj, Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(CaptionString & "~" & dtCboVal.Rows(intLoop).Item(IIf(DsCol = 1, 0, 1)))), dtCboVal.Rows(intLoop).Item(IIf(DsCol = 1, 0, 1)))
                    Else
                        Add2DropDown(cboObj, dtCboVal.Rows(intLoop).Item(DsCol), dtCboVal.Rows(intLoop).Item(IIf(DsCol = 1, 0, 1)))
                    End If
                End If

            Next
        End Sub
        Public Sub FillDropDown(ByVal cboObj As DropDownList, ByVal dtCboVal As DataTable, ByVal DsCol As String, ByVal IDCol As String)
            Dim intLoop As Integer
            cboObj.Items.Clear()
            For intLoop = 0 To dtCboVal.Rows.Count - 1
                Add2DropDown(cboObj, dtCboVal.Rows(intLoop).Item(DsCol), dtCboVal.Rows(intLoop).Item(IDCol))
            Next
        End Sub
        Public Sub FillDropDown(ByVal cboObj As DropDownList, ByVal strCboVal As String)
            Dim intLoop As Integer
            Dim arrCboVal(), arrTemp() As String
            arrCboVal = strCboVal.Split("|")
            cboObj.Items.Clear()
            For intLoop = 0 To arrCboVal.Length - 1
                If Trim(arrCboVal(intLoop)) <> "" Then
                    arrTemp = arrCboVal(intLoop).Split("~")
                    If arrTemp.Length > 1 Then
                        Add2DropDown(cboObj, arrTemp(0), arrTemp(1))
                    Else
                        Add2DropDown(cboObj, arrCboVal(intLoop), intLoop)
                    End If
                End If
            Next
        End Sub
        Public Sub FindDropDown(ByVal cboObj As DropDownList, ByVal strCboVal As String)
            If Not IsNothing(cboObj.Items.FindByValue(strCboVal)) Then
                cboObj.SelectedValue = strCboVal
                '    cboObj.Items.FindByValue(strCboVal).Selected = True
            End If
        End Sub
        Public Function FindFromRadioList(ByVal sOptionList As String, ByVal iVal As Integer, ByVal iPos As Integer) As String
            Dim str, aOption(), aCol() As String
            Dim iLoop As Integer

            str = ""
            aOption = Split(Trim(sOptionList), "|")
            For iLoop = 0 To aOption.Length - 1
                aCol = Split(Trim(aOption(iLoop)), "~")
                If Val(aCol(1)) = iVal Then
                    If iPos < aCol.Length Then Return Trim(aCol(iPos))
                    Return ""
                End If
            Next

            Return str
        End Function
        Public Function FindFirstValue(ByVal sOptionList As String) As Integer
            Dim aOption() As String
            aOption = Split(Trim(sOptionList), "|")
            aOption = Split(Trim(aOption(0)), "~")
            If aOption.Length > 1 Then Return Val(aOption(1))

            Return 0
        End Function
        Public Sub SetDropdownListOrLiteral(ByVal cboObj As DropDownList, ByVal ltlObj As Literal)
            ltlObj.Visible = Not cboObj.Visible
            If cboObj.Items.Count > 0 Then
                ltlObj.Text = "&nbsp;" & cboObj.SelectedItem.Text & "&nbsp;"
            Else : ltlObj.Text = "&nbsp;"
            End If
        End Sub
        Public Function GetDropDownValue(ByVal cboObj As DropDownList) As String
            Try
                GetDropDownValue = cboObj.SelectedValue
            Catch ex As Exception
                GetDropDownValue = ""
            End Try
        End Function
        Public Sub FillListGenDef(ByVal cboComm As DropDownList, ByVal strGenID As String, Optional ByVal strFilter As String = "", Optional ByVal strNoneItem As String = "")
            FillGenDef(cboComm, strGenID, "", strFilter, strNoneItem)
        End Sub
        Public Sub FillGenDef(ByVal cboGen As DropDownList, ByVal strGenID As String, Optional ByVal strSelect As String = "", Optional ByVal strWhere As String = "", Optional ByVal strNoneItem As String = "", Optional ByVal strOrderBy As String = "")
            Dim dtG As DataTable
            If (strGenID = "180") Then strSelect = "MainDescr + Case convert(char,Abbrv) When '' Then '' Else ' ('+ Abbrv +')' End"
            dtG = FillGenDef(strGenID, strSelect, strWhere, strNoneItem, strOrderBy)
            FillDropDown(cboGen, dtG, 0)
        End Sub
        Public Function FillHTMLComboGenDef(ByVal strComboName As String, ByVal strGenID As String, ByVal strSelectedValue As String, ByVal Editable As Boolean, Optional ByVal strComboOnChange As String = "", Optional ByVal strSelect As String = "", Optional ByVal strWhere As String = "", Optional ByVal strNoneItem As String = "", Optional ByVal strOrderBy As String = "", Optional ByVal strWidth As String = "100%", Optional ByVal strStyle As String = "", Optional ByVal strClass As String = "", Optional ByVal strHeight As String = "100%") As String
            Dim dtG As DataTable
            dtG = FillGenDef(strGenID, strSelect, strWhere, strNoneItem, strOrderBy)
            FillHTMLComboGenDef = BuildHTMLCombo(dtG, strComboName, strSelectedValue, strComboOnChange, 0, Editable, strWidth, strStyle, strClass, , strHeight)
        End Function

        Public Function FillGenDef(ByVal strGenID As String, Optional ByVal strSelect As String = "", Optional ByVal strWhere As String = "", Optional ByVal strNoneItem As String = "", Optional ByVal strOrderBy As String = "") As DataTable
            Dim strQry As String
            Dim ds As DataSet

            strQry = " Select " & IIf(Trim(strSelect) = "", "MainDescr", strSelect) & " As MainDescr, pGenRowID, 1 as recType " & _
                 " From GenMst Where GenID = '" & strGenID & "' And recEnable = 1 "
            If Trim(strWhere) <> "" Then strQry &= " And " & strWhere & " "

            If Trim(strNoneItem) <> "" Then
                strQry &= "             UNION           " & _
                    " Select '" & Trim(strNoneItem) & "' As MainDescr, '' As pGenRowID, 0 as recType "
            End If

            strQry &= " Order By recType, " & IIf(Trim(strOrderBy) = "", "MainDescr", Trim(strOrderBy)) & " "

            ds = CommonFxn.GetData(strQry)
            Return ds.Tables(0)
        End Function
        Public Sub FillActivityCalendarTemplates(ByVal cboGen As DropDownList, Optional ByVal strActivityCalendarType As String = "", Optional ByVal strSelect As String = "", Optional ByVal strWhere As String = "", Optional ByVal strNoneItem As String = "", Optional ByVal strOrderBy As String = "")
            Dim strQry As String
            Dim ds As DataSet

            strQry = " Select pRowID, " & IIf(Trim(strSelect) = "", "ProdRoute", strSelect) & " As MainDescr, 1 as recType " & _
                 " From TnAMasterRoute Where recEnable = 1 "
            If Trim(strActivityCalendarType) <> "" Then strQry &= " And ActivityCalendarType in (" & strActivityCalendarType & ") "
            If Trim(strWhere) <> "" Then strQry &= " And " & strWhere & " "

            If Trim(strNoneItem) <> "" Then strQry &= " UNION Select '', '" & Trim(strNoneItem) & "', 0 as recType "

            strQry &= " Order By recType, " & IIf(Trim(strOrderBy) = "", "MainDescr", Trim(strOrderBy)) & " "

            ds = CommonFxn.GetData(strQry)
            FillDropDown(cboGen, ds.Tables(0))
        End Sub
        Public Sub FillFiscalYear(ByVal cboFinYr As DropDownList, Optional ByVal strSelect As String = "", Optional ByVal strWhere As String = "", Optional ByVal strNoneItem As String = "")
            Dim strQry As String
            Dim ds As DataSet

            strQry = " Select pRowID, " & IIf(Trim(strSelect) = "", "YearName +' ('+Convert(varchar(3),FromDate)+'-'+Convert(varchar(3),ToDate)+')'", strSelect) & " As YearName, 1 as recType " & _
                 " From FinancialYear Where 1=1 "
            If Trim(strWhere) <> "" Then strQry &= " And " & strWhere & " "

            If Trim(strNoneItem) <> "" Then
                strQry &= "             UNION           " & _
                    " Select '' As pGenRowID, " & _
                    " '" & Trim(strNoneItem) & "' As MainDescr, 0 as recType "
            End If
            strQry &= " Order By recType, ToDate, YearName, pRowID "
            ds = CommonFxn.GetData(strQry)
            FillDropDown(cboFinYr, ds.Tables(0))
        End Sub
        Public Sub FillItemSizes(ByVal cboGen As DropDownList, ByVal strItemID As String, Optional ByVal strNoneItem As String = "", Optional ByVal strSelectedSize As String = "")
            Dim strQry As String
            Dim ds As DataSet

            strQry = "Select gdSz.pRowID, gdSz.SizeGroupDescr, gdSz.SeqNo, 2 As recType " & _
                " From ItemMst itm " & _
                " Inner Join GenSizeGroupMst gdSz on gdSz.GenRowID = itm.SizeGroupID " & _
                " Where itm.pRowID = '" & Trim(strItemID) & "' "

            If Trim(strSelectedSize) <> "" Then
                strQry &= "             UNION           " & _
                    " Select gdSz.pRowID, gdSz.SizeGroupDescr, 0 As SeqNo, 1 As recType " & _
                    " From GenSizeGroupMst gdSz " & _
                    " Where gdSz.pRowID = '" & Trim(strSelectedSize) & "' "
            End If

            If Trim(strNoneItem) <> "" Then
                strQry &= "             UNION           " & _
                    " Select '' As pRowID, '" & Trim(strNoneItem) & "' As SizeGroupDescr, 0 As SeqNo,  0 As recType "
            End If

            strQry = " Select sz.pRowID, sz.SizeGroupDescr, MIN(sz.SeqNo) As SeqNo, MIN(sz.recType) As recType " & _
                " FROM (" & strQry & ") sz " & _
                " GROUP BY sz.pRowID, sz.SizeGroupDescr " & _
                " ORDER BY recType, SeqNo, SizeGroupDescr "

            ds = CommonFxn.GetData(strQry)
            FillDropDown(cboGen, ds.Tables(0))
        End Sub
        Public Function GetSizesForAnItem(ByVal strItemID As String) As String
            Dim intLoop As Integer
            Dim strQry As String
            Dim ds As DataSet

            strQry = "Select gdSz.pRowID, gdSz.SizeGroupDescr " & _
                " From ItemMst itm " & _
                " inner Join GenSizeGroupMst gdSz on gdSz.GenRowID = itm.SizeGroupID " & _
                " Where itm.pRowID = '" & Trim(strItemID) & "' " & _
                " Order by gdSz.SeqNo "
            ds = CommonFxn.GetData(strQry)

            strQry = ""
            For intLoop = 0 To ds.Tables(0).Rows.Count - 1
                strQry &= IIf(Trim(strQry) = "", "", "|") _
                    & ds.Tables(0).Rows(intLoop).Item("SizeGroupDescr") _
                    & "~" _
                    & ds.Tables(0).Rows(intLoop).Item("pRowID")
            Next
            Return strQry
        End Function
        Public Sub FillSysData(ByVal cboGen As DropDownList, ByVal strGenID As String, Optional ByVal strMainID As String = "", Optional ByVal strSelect As String = "", Optional ByVal strWhere As String = "", Optional ByVal strNoneItem As String = "", Optional ByVal CaptionString As String = "")
            Dim dtG As DataTable
            dtG = FillSysData(strGenID, strMainID, strSelect, strWhere, strNoneItem)
            FillDropDown(cboGen, dtG, DsCol:=0, CaptionString:=CaptionString, strWhere:=strWhere)
        End Sub
        Public Function FillHTMLComboSysData(ByVal strComboName As String, ByVal strGenID As String, ByVal strMainID As String, ByVal strSelectedValue As String, ByVal Editable As Boolean, Optional ByVal strComboOnChange As String = "", Optional ByVal strSelect As String = "", Optional ByVal strWhere As String = "", Optional ByVal strNoneItem As String = "", Optional ByVal strWidth As String = "100%") As String
            Dim dtG As DataTable
            dtG = FillSysData(strGenID, strMainID, strSelect, strWhere, strNoneItem)
            FillHTMLComboSysData = BuildHTMLCombo(dtG, strComboName, strSelectedValue, strComboOnChange, 0, Editable, strWidth)
        End Function
        Public Function FillSysData(ByVal strGenID As String, Optional ByVal strMainID As String = "", Optional ByVal strSelect As String = "", Optional ByVal strWhere As String = "", Optional ByVal strNoneItem As String = "") As DataTable
            Dim strQry As String
            Dim ds As DataSet
            If strMainID = "01" Then
                strQry = " Select " & IIf(Trim(strSelect) = "", IIf(Trim(strMainID) <> "", "SubDescr", "MainDescr"), strSelect) & " As SysDescr, " & _
              " " & IIf(Trim(strMainID) <> "", "SubID", "MainID") & " As SysID, 1 As recType " & _
              " From SysData22 Where GenID = '" & strGenID & "' And SubID <> '20' "
                If Trim(strMainID) <> "" Then strQry &= " And MainID = '" & strMainID & "' "
                If Trim(strWhere) <> "" Then strQry &= "  And " & strWhere & " "

                If Trim(strNoneItem) <> "" Then
                    strQry &= "             UNION           " & _
                        " Select '" & Trim(strNoneItem) & "', '', 0 "
                End If
                strQry &= " Order By SysID "

            ElseIf strMainID = "11" Then
                strQry = " Select " & IIf(Trim(strSelect) = "", IIf(Trim(strMainID) <> "", "SubDescr", "MainDescr"), strSelect) & " As SysDescr, " & _
             " " & IIf(Trim(strMainID) <> "", "SubID", "MainID") & " As SysID, 1 As recType " & _
             " From SysData22 Where GenID = '" & strGenID & "'  "
                If Trim(strMainID) <> "" Then strQry &= " And MainID = '" & strMainID & "' and SubID <>'40' and SubID <>'45' "
                If Trim(strWhere) <> "" Then strQry &= "  And " & strWhere & " "

                If Trim(strNoneItem) <> "" Then
                    strQry &= "             UNION           " & _
                        " Select '" & Trim(strNoneItem) & "', '', 0 "
                End If
                strQry &= " Order By SysID "


            ElseIf strMainID = "51" Then

                If strWhere = "302015000" Then
                    strQry = " Select " & IIf(Trim(strSelect) = "", IIf(Trim(strMainID) <> "", "SubDescr", "MainDescr"), strSelect) & " As SysDescr, " & _
                               " " & IIf(Trim(strMainID) <> "", "SubID", "MainID") & " As SysID, 1 As recType " & _
                               " From SysData22 Where GenID = '" & strGenID & "'  and SubID <>'30' and SubID <>'35' and SubID <>'40' and SubID <>'45'  "
                    If Trim(strMainID) <> "" Then strQry &= " And MainID = '" & strMainID & "' "


                    If Trim(strNoneItem) <> "" Then
                        strQry &= "             UNION           " & _
                            " Select '" & Trim(strNoneItem) & "', '', 0 "
                    End If
                    strQry &= " Order By SysID "
                Else
                    strQry = " Select " & IIf(Trim(strSelect) = "", IIf(Trim(strMainID) <> "", "SubDescr", "MainDescr"), strSelect) & " As SysDescr, " & _
                    " " & IIf(Trim(strMainID) <> "", "SubID", "MainID") & " As SysID, 1 As recType " & _
                    " From SysData22 Where GenID = '" & strGenID & "'  and SubID <>'30' and SubID <>'35' and SubID <>'40' and SubID <>'45' and SubID <>'50' and SubID <>'55' and SubID <>'60' "
                    If Trim(strMainID) <> "" Then strQry &= " And MainID = '" & strMainID & "' "
                    If Trim(strWhere) <> "" Then strQry &= "  And " & strWhere & " "

                    If Trim(strNoneItem) <> "" Then
                        strQry &= "             UNION           " & _
                            " Select '" & Trim(strNoneItem) & "', '', 0 "
                    End If
                    strQry &= " Order By SysID "
                End If



            ElseIf strMainID = "71" Then
                strQry = " Select " & IIf(Trim(strSelect) = "", IIf(Trim(strMainID) <> "", "SubDescr", "MainDescr"), strSelect) & " As SysDescr, " & _
             " " & IIf(Trim(strMainID) <> "", "SubID", "MainID") & " As SysID, 1 As recType " & _
             " From SysData22 Where GenID = '" & strGenID & "'  "
                If Trim(strMainID) <> "" Then strQry &= " And MainID = '" & strMainID & "' "
                If Trim(strWhere) <> "" Then strQry &= "  And " & strWhere & " "

                If Trim(strNoneItem) <> "" Then
                    strQry &= "             UNION           " & _
                        " Select '" & Trim(strNoneItem) & "', '', 0 "
                End If
                strQry &= " Order By SysID "

            ElseIf strMainID = "66" Then
                strQry = " Select " & IIf(Trim(strSelect) = "", IIf(Trim(strMainID) <> "", "SubDescr", "MainDescr"), strSelect) & " As SysDescr, " & _
             " " & IIf(Trim(strMainID) <> "", "SubID", "MainID") & " As SysID, 1 As recType " & _
             " From SysData22 Where GenID = '" & strGenID & "'  "
                If Trim(strMainID) <> "" Then strQry &= " And MainID = '" & strMainID & "' "
                If Trim(strWhere) <> "" Then strQry &= "  And " & strWhere & " "

                If Trim(strNoneItem) <> "" Then
                    strQry &= "             UNION           " & _
                        " Select '" & Trim(strNoneItem) & "', '', 0 "
                End If
                strQry &= " Order By SysID "
            Else
                strQry = " Select " & IIf(Trim(strSelect) = "", IIf(Trim(strMainID) <> "", "SubDescr", "MainDescr"), strSelect) & " As SysDescr, " & _
              " " & IIf(Trim(strMainID) <> "", "SubID", "MainID") & " As SysID, 1 As recType " & _
              " From SysData22 Where GenID = '" & strGenID & "' "
                If Trim(strMainID) <> "" Then strQry &= " And MainID = '" & strMainID & "' "
                If Trim(strWhere) <> "" Then strQry &= " And " & strWhere & " "

                If Trim(strNoneItem) <> "" Then
                    strQry &= "             UNION           " & _
                        " Select '" & Trim(strNoneItem) & "', '', 0 "
                End If
                strQry &= " Order By SysID "
            End If



            ds = CommonFxn.GetData(strQry)
            Return ds.Tables(0)
        End Function

        Public Sub FillOptionList(ByVal cboGen As DropDownList, Optional ByVal strSelect As String = "", Optional ByVal strWhere As String = "", Optional ByVal strNoneItem As String = "")
            Dim dtG As DataTable
            dtG = FillOptionList(strSelect, strWhere, strNoneItem)
            FillDropDown(cboGen, dtG, 0)
        End Sub
        Public Function FillHTMLComboOptionList(ByVal strComboName As String, ByVal strSelectedValue As String, ByVal Editable As Boolean, Optional ByVal strComboOnChange As String = "", Optional ByVal strSelect As String = "", Optional ByVal strWhere As String = "", Optional ByVal strNoneItem As String = "", Optional ByVal strWidth As String = "100%") As String
            Dim dtG As DataTable
            dtG = FillOptionList(strSelect, strWhere, strNoneItem)
            FillHTMLComboOptionList = BuildHTMLCombo(dtG, strComboName, strSelectedValue, strComboOnChange, 0, Editable, strWidth)
        End Function
        Public Function FillOptionList(Optional ByVal strSelect As String = "", Optional ByVal strWhere As String = "", Optional ByVal strNoneItem As String = "") As DataTable
            Dim strQry As String
            Dim ds As DataSet
            strQry = " Select " & IIf(Trim(strSelect) = "", "o.OptionName", strSelect) & " As MainDescr, o.OptionID, 1 As recType " & _
                             " FROM OptionTable o " & _
                             " INNER JOIN UserRecords ur on Substring(ur.OptionID1,1,6) + Substring(ur.OptionID3,1,3) = o.OptionID " & _
                             " Where 1=1 "
            If Trim(strWhere) <> "" Then strQry &= " And " & strWhere & " "

            If Trim(strNoneItem) <> "" Then
                strQry &= "             UNION           " & _
                    " Select '" & Trim(strNoneItem) & "' As MainDescr, '' As OptionID, 0 As recType "
            End If

            strQry &= " Order By recType, MainDescr "

            ds = CommonFxn.GetData(strQry)
            Return ds.Tables(0)
        End Function

        Public Sub FillTnA(ByVal cboGen As DropDownList, ByVal strTnAType As String, Optional ByVal strSelect As String = "", Optional ByVal strWhere As String = "", Optional ByVal strNoneItem As String = "")
            Dim strQry As String
            Dim ds As DataSet

            strQry = " Select pRowID, " & IIf(Trim(strSelect) = "", "ActivityDescr", strSelect) & " As MainDescr, SeqNo " & _
                 " From TnAMst Where TnAType = '" & strTnAType & "' And recEnable = 1 "
            If Trim(strWhere) <> "" Then strQry &= " And " & strWhere & " "

            If Trim(strNoneItem) <> "" Then
                strQry &= "             UNION           " & _
                    " Select '' As pRowID, '" & Trim(strNoneItem) & "' As MainDescr, 0 As SeqNo "
            End If

            strQry &= " Order By SeqNo, MainDescr "

            ds = CommonFxn.GetData(strQry)
            FillDropDown(cboGen, ds.Tables(0))
        End Sub
        Public Sub FillStatDrill(ByVal cboGen As DropDownList, ByVal strStatID As String, Optional ByVal strWhere As String = "", Optional ByVal strNoneItem As String = "")
            Dim strQry As String
            Dim ds As DataSet

            strQry = " Select MainID As pRowID, LevelDescr As MainDescr " & _
                " From sysStatDrill " & _
                " Where StatID = '" & strStatID & "' "
            If Trim(strWhere) <> "" Then strQry &= " And " & strWhere & " "

            If Trim(strNoneItem) <> "" Then
                strQry &= "             UNION           " & _
                    " Select '' As pRowID, '" & Trim(strNoneItem) & "' As MainDescr "
            End If
            strQry &= " Order By pRowID "

            ds = CommonFxn.GetData(strQry)
            FillDropDown(cboGen, ds.Tables(0))
        End Sub
        Public Sub FillInspectionLevel(ByVal cboGen As DropDownList, Optional ByVal strInspectionType As String = "")
            Dim strQry As String
            Dim ds As DataSet

            strQry = " Select pRowID, " & IIf(Trim(strInspectionType) = "", "Case InspAbbrv When '' Then InspDescr Else InspAbbrv End", "QualityLevel") & " As LevelDescr " & _
                " From " & IIf(Trim(strInspectionType) = "", "InsplvlHdr", "QualityLevel") & " " & _
                " Where recEnable = '1' " & _
                " Order by LevelDescr Desc "
            ds = CommonFxn.GetData(strQry)
            FillDropDown(cboGen, ds.Tables(0))
        End Sub
        Public Function FillHTMLInspectionLevel(ByVal strComboName As String, ByVal strSelectedValue As String, ByVal Editable As Boolean, Optional ByVal strInspectionType As String = "", Optional ByVal strComboOnChange As String = "", Optional ByVal strWidth As String = "100%") As String
            Dim strQry As String
            Dim ds As DataSet
            strQry = " Select " & IIf(Trim(strInspectionType) = "", "Case InspAbbrv When '' Then InspDescr Else InspAbbrv End", "QualityLevel") & " As LevelDescr, pRowID, 1 As recType " & _
                " From " & IIf(Trim(strInspectionType) = "", "InsplvlHdr", "QualityLevel") & " " & _
                " Where recEnable = '1' " & _
                " Order by LevelDescr Desc "
            ds = CommonFxn.GetData(strQry)
            FillHTMLInspectionLevel = BuildHTMLCombo(ds.Tables(0), strComboName, strSelectedValue, strComboOnChange, 0, Editable, strWidth)
        End Function
#End Region

#Region " Datatable to javascript Array "
        Public Sub JSComboArray(ByVal dtCbo As DataTable, ByVal strName As String)
            Dim iCboLoop As Integer

            HttpContext.Current.Response.Write("function " & strName & "Record(id, ds)" & vbNewLine)
            HttpContext.Current.Response.Write("{" & vbNewLine)
            HttpContext.Current.Response.Write("this.id = id;" & vbNewLine)
            HttpContext.Current.Response.Write("this.ds = ds;" & vbNewLine)
            HttpContext.Current.Response.Write("}" & vbNewLine)

            HttpContext.Current.Response.Write("" & strName & "Array = new Array(")
            If Not IsNothing(dtCbo) Then
                For iCboLoop = 0 To dtCbo.Rows.Count - 1
                    HttpContext.Current.Response.Write("new " & strName & "Record(" & Chr(34) & dtCbo.Rows(iCboLoop).Item(0) & Chr(34) & "," _
                        & Chr(34) & Replace(Replace(dtCbo.Rows(iCboLoop).Item(1), "'", "\'"), Chr(34), "\" & Chr(34)) & Chr(34) & ")" _
                        & IIf(iCboLoop <> dtCbo.Rows.Count - 1, ", ", ""))
                Next
            End If
            HttpContext.Current.Response.Write(");" & vbNewLine)

        End Sub

        Public Function JSComboArrayX(ByVal dtCbo As DataTable, ByVal strName As String, Optional ByVal blnAddDefault As Boolean = True, Optional ByVal DefaultStr As String = "---Select----") As String
            Dim iCboLoop As Integer
            Dim sbScript As New System.Text.StringBuilder
            sbScript.Append("           " & vbNewLine)

            sbScript.Append(" function " & strName & "Record(id, ds)" & vbNewLine)
            sbScript.Append(" {" & vbNewLine)
            sbScript.Append(" this.id = id;" & vbNewLine)
            sbScript.Append(" this.ds = ds;" & vbNewLine)
            sbScript.Append(" }" & vbNewLine)

            sbScript.Append(" " & strName & "Array = new Array(")
            If (blnAddDefault) Then
                sbScript.Append(" new " & strName & "Record(" & Chr(34) & "" & Chr(34) & "," & Chr(34) & DefaultStr & Chr(34) & ")")
            End If
            If Not IsNothing(dtCbo) Then
                For iCboLoop = 0 To dtCbo.Rows.Count - 1
                    sbScript.Append(IIf(blnAddDefault And iCboLoop = 0, ", ", "") & " new " & strName & "Record(" & Chr(34) & dtCbo.Rows(iCboLoop).Item(0) & Chr(34) & "," _
                        & Chr(34) & Replace(Replace(dtCbo.Rows(iCboLoop).Item(1), "'", "\'"), Chr(34), "\" & Chr(34)) & Chr(34) & ")" _
                        & IIf(iCboLoop <> dtCbo.Rows.Count - 1, ", ", ""))
                Next
            End If
            sbScript.Append(" );" & vbNewLine)
            Return sbScript.ToString()
        End Function

        Public Function JSComboArrayWithMultipleColumn(ByVal dtCbo As DataTable, ByVal strName As String, Optional ByVal strColumnName As String = "", Optional ByVal DefaultStr As String = "") As String
            Dim iRowLoop, iColLoop, iColIdx As Integer
            Dim arr(), arrCol(), arrIdx(), strVal As String
            Dim sbScript As New System.Text.StringBuilder
            If (Trim(strColumnName) = "") Then strColumnName = "id~ds|0~1"

            arr = strColumnName.Split("|")
            If (arr.Length < 2 OrElse Trim(arr(0)) = "" OrElse Trim(arr(1)) = "") Then Return ""
            arrCol = arr(0).Split("~") : arrIdx = arr(1).Split("~")
            If (arrCol.Length <> arrIdx.Length) Then Return ""

            sbScript.Append("           " & vbNewLine)
            sbScript.Append(" function " & strName & "Record(" + Replace(arr(0), "~", ",") + ")" & vbNewLine)
            sbScript.Append(" {" & vbNewLine)
            For iColLoop = 0 To arrCol.Length - 1
                sbScript.Append(" this." + arrCol(iColLoop) + " = " + arrCol(iColLoop) + ";" & vbNewLine)
            Next
            sbScript.Append(" }" & vbNewLine)

            sbScript.Append(" " & strName & "Array = new Array(")

            If Trim(DefaultStr) <> "" Then
                sbScript.Append(" new " & strName & "Record(" & Chr(34) & "" & Chr(34) & "," & Chr(34) & Replace(DefaultStr, Chr(34), "\" & Chr(34)) & Chr(34) & ")")
                If Not IsNothing(dtCbo) AndAlso dtCbo.Rows.Count > 0 Then sbScript.Append(", " & vbNewLine)
            End If


            If Not IsNothing(dtCbo) Then
                For iRowLoop = 0 To dtCbo.Rows.Count - 1
                    strVal = IIf((iRowLoop > 0 AndAlso iRowLoop < dtCbo.Rows.Count), ", ", "")
                    strVal += " new " & strName & "Record("

                    For iColLoop = 0 To arrIdx.Length - 1
                        iColIdx = Val(arrIdx(iColLoop))
                        strVal += Chr(34) & Replace(Replace(dtCbo.Rows(iRowLoop).Item(iColIdx), "'", "&#39;"), Chr(34), "\" & Chr(34)) & Chr(34)
                        strVal += IIf((iColLoop < arrIdx.Length - 1), ", ", "")
                    Next
                    strVal += ")"
                    sbScript.Append(strVal & vbNewLine)
                Next
            End If
            sbScript.Append(" );" & vbNewLine)
            Return sbScript.ToString()
        End Function

        Public Function JSComboArray(ByVal strName As String, Optional ByVal strColumnName As String = "", Optional ByVal DefaultStr As String = "") As String
            Dim iColLoop As Integer
            Dim arr(), arrCol(), arrVal(), strVal As String
            Dim sbScript As New System.Text.StringBuilder
            If (Trim(strColumnName) = "") Then Return ""

            arr = strColumnName.Split("|")
            If (arr.Length < 2 OrElse Trim(arr(0)) = "" OrElse Trim(arr(1)) = "") Then Return ""
            arrCol = arr(0).Split("~") : arrVal = arr(1).Split("~")
            If (arrCol.Length <> arrVal.Length) Then Return ""

            sbScript.Append("           " & vbNewLine)
            sbScript.Append(" function " & strName & "Record(" + Replace(arr(0), "~", ",") + ")" & vbNewLine)
            sbScript.Append(" {" & vbNewLine)
            For iColLoop = 0 To arrCol.Length - 1
                sbScript.Append(" this." + arrCol(iColLoop) + " = " + arrCol(iColLoop) + ";" & vbNewLine)
            Next
            sbScript.Append(" }" & vbNewLine)

            sbScript.Append(" " & strName & "Array = new Array(")

            If (Trim(DefaultStr) <> "") Then
                sbScript.Append(" new " & strName & "Record(" & Chr(34) & "" & Chr(34) & "," & Chr(34) & DefaultStr & Chr(34) & ")")
                sbScript.Append(", " & vbNewLine)
            End If

            strVal = ""
            If arrVal.Length > 0 Then
                strVal += " new " & strName & "Record("
                For iColLoop = 0 To arrVal.Length - 1
                    strVal += Chr(34) & Replace(Trim(arrVal(iColLoop)), "'", "&#39;") & Chr(34)
                    strVal += IIf((iColLoop < arrVal.Length - 1), ", ", "")
                Next
                strVal += ")"
                sbScript.Append(strVal & vbNewLine)
            End If
            sbScript.Append(" );" & vbNewLine)
            Return sbScript.ToString()
        End Function


        Public Function FillDropDownJS(ByVal dtCbo As DataTable, ByVal cboName As String, ByVal hdName As String, ByVal ObjPref As String, Optional ByVal IntiCombo As Boolean = False) As String
            Dim iCboLoop As Integer

            HttpContext.Current.Response.Write("function Fill" & cboName & "Combo()" & vbNewLine)
            HttpContext.Current.Response.Write("{" & vbNewLine)
            HttpContext.Current.Response.Write("if(" & ObjPref & cboName & " == null) return;" & vbNewLine)
            HttpContext.Current.Response.Write("var i;" & vbNewLine)
            HttpContext.Current.Response.Write("for (i = " & ObjPref & cboName & ".options.length; i >= 0; i--)" & vbNewLine)
            HttpContext.Current.Response.Write("" & ObjPref & cboName & ".options[i] = null;" & vbNewLine)

            For iCboLoop = 0 To dtCbo.Rows.Count - 1
                HttpContext.Current.Response.Write("" & ObjPref & cboName & ".options[" & iCboLoop & "] = new Option('" & Replace(dtCbo.Rows(iCboLoop).Item(1), "'", "&#39;") & "');" & vbNewLine)
                HttpContext.Current.Response.Write("" & ObjPref & cboName & ".options[" & iCboLoop & "].value = '" & Replace(dtCbo.Rows(iCboLoop).Item(0), "'", "&#39;") & "';" & vbNewLine)
            Next

            HttpContext.Current.Response.Write("if(" & ObjPref & hdName & " != null)" & vbNewLine)
            HttpContext.Current.Response.Write("" & ObjPref & cboName & ".value = allTrim(" & ObjPref & hdName & ".value);" & vbNewLine)

            If IntiCombo Then
                HttpContext.Current.Response.Write("if(" & ObjPref & cboName & ".selectedIndex < 0) {" & vbNewLine)
                HttpContext.Current.Response.Write("" & ObjPref & cboName & ".selectedIndex = 0;" & vbNewLine)
                HttpContext.Current.Response.Write("" & ObjPref & hdName & ".value = allTrim(" & ObjPref & cboName & ".value);" & vbNewLine)
                HttpContext.Current.Response.Write("}" & vbNewLine)
            End If
            HttpContext.Current.Response.Write("}" & vbNewLine)

            Return "Fill" & cboName & "Combo();" & vbNewLine
        End Function

        Public Function GetDataTableToString(ByVal strQuery As String) As String
            GetDataTableToString = ""
            Dim ds As DataSet
            Dim i As Integer
            ds = CommonFxn.GetData(strQuery)
            If Not IsNothing(ds) And ds.Tables(0).Rows.Count > 0 Then
                For i = 0 To ds.Tables(0).Rows.Count - 1
                    GetDataTableToString &= IIf(Trim(GetDataTableToString) <> "", "|", "") _
                        & ds.Tables(0).Rows(i).Item("Descr") _
                        & "~" & ds.Tables(0).Rows(i).Item("ID")
                Next
            End If
            Return GetDataTableToString
        End Function

        Public Function GetGenMstDataTable(ByVal strGenID As String, Optional ByVal strSelect As String = "", Optional ByVal strWhere As String = "", Optional ByVal strNoneItem As String = "", Optional ByVal strOrderBy As String = "") As DataTable
            Dim strQry As String
            Dim ds As DataSet

            strQry = " Select pGenRowID, " & IIf(Trim(strSelect) = "", "MainDescr", strSelect) & " As MainDescr, 1 as recType " & _
                 " From GenMst Where GenID = '" & strGenID & "' And recEnable = 1 "
            If Trim(strWhere) <> "" Then strQry &= " And " & strWhere & " "

            If Trim(strNoneItem) <> "" Then
                strQry &= "             UNION           " & _
                    " Select '" & Trim(strNoneItem) & "' As MainDescr, '' As pGenRowID, 0 as recType "
            End If

            strQry &= " Order By recType, " & IIf(Trim(strOrderBy) = "", "MainDescr", Trim(strOrderBy)) & " "

            ds = CommonFxn.GetData(strQry)
            Return ds.Tables(0)
        End Function

        Public Function GetInspectionLevelDataTable(Optional ByVal strInspectionType As String = "") As DataTable
            Dim strQry As String
            Dim ds As DataSet

            strQry = " SELECT pRowID, " & IIf(Trim(strInspectionType) = "", "Case InspAbbrv When '' Then InspDescr Else InspAbbrv End", "QualityLevel") & " As LevelDescr " & _
                " FROM " & IIf(Trim(strInspectionType) = "", "InsplvlHdr", "QualityLevel") & " " & _
                " WHERE recEnable = '1' " & _
                " ORDER BY LevelDescr Desc "
            ds = CommonFxn.GetData(strQry)
            Return ds.Tables(0)
        End Function
#End Region

#Region " Fill Master Combo "
        'Public Sub FillCommunityList(ByVal cboComm As DropDownList, Optional ByVal strNoneItem As String = "")
        '    Dim strQry As String
        '    Dim ds As DataSet
        '    If Trim(CommonFxn.User.CommunityID) = "" Then
        '        strQry = " Select pRowID As CommunityID, DisplayName As CommunityName " & _
        '            " From AssoHeader where AssoType = '04' "
        '        If Trim(strNoneItem) <> "" Then
        '            strQry &= " UNION Select '' As CommunityID, '" & Trim(strNoneItem) & "' As CommunityName "
        '        End If
        '    Else
        '        strQry = " Select '" & Trim(CommonFxn.User.CommunityID) & "' As CommunityID, " & _
        '            " '" & Trim(CommonFxn.User.CommunityName) & "' As CommunityName "
        '    End If

        '    strQry &= " Order By CommunityName "

        '    ds = CommonFxn.GetData(strQry)
        '    FillDropDown(cboComm, ds.Tables(0))
        'End Sub
        Public Sub FillCompany(ByVal cboComm As DropDownList)
            FillDropDown(cboComm, LoadCompany("", ""))
        End Sub
        Public Sub FillCompanyAsAssociated(ByVal cboComm As DropDownList, ByVal strSubTeamHdrID As String, Optional ByVal strSelectedCompanyID As String = "", Optional ByVal strNoneItem As String = "")
            Dim strValue As String
            Dim dtCompany As DataTable

            dtCompany = LoadCompany(strSubTeamHdrID)
            If dtCompany.Rows.Count < 1 Then dtCompany = LoadCompany()

            If dtCompany.Rows.Count > 0 And Trim(strSelectedCompanyID) <> "" Then
                If dtCompany.Select("CompanyID='" & Trim(strSelectedCompanyID) & "'").Length < 1 Then
                    cboComm.Items.Clear()
                    strValue = RetrieveInfo("AssoHeader", "pRowID = '" & Trim(strSelectedCompanyID) & "'", "DisplayName")
                    Add2DropDown(cboComm, Trim(strValue), Trim(strSelectedCompanyID))
                    Exit Sub
                End If
            End If
            FillDropDown(cboComm, dtCompany)
        End Sub
        Public Function LoadCompany(Optional ByVal strSubTeamHdrID As String = "", Optional ByVal strNoneItem As String = "") As DataTable
            Dim strQry As String
            Dim ds As DataSet

            strQry = " Select Asso.pRowID As CompanyID, Asso.DisplayName As CompanyName, " & _
                "   ISNULL(co.pRowID,'') As CORowID, 1 As RecType " & _
                " From AssoHeader Asso " & _
                " Left join CompanyMaster co on co.AssoID = Asso.pRowID " & _
                " Where Asso.AssociateTypeID = '91' "
            If Trim(strSubTeamHdrID) <> "" Then
                strQry &= "   AND Asso.pRowID in (Select st.CompanyID From SubTeamCompanyDtl st " & _
                    "                           Where st.SubTeamHdrID = '" & Trim(strSubTeamHdrID) & "' " & _
                    "                                   AND st.CompanyID = Asso.pRowID) "
            End If

            If Trim(strNoneItem) <> "" Then
                strQry &= " UNION Select '' As CompanyID, '" & Trim(strNoneItem) & "' As CompanyName, " & _
                " '' As CORowID, 0 As RecType "
            End If

            strQry &= " Order by CompanyName "

            ds = CommonFxn.GetData(strQry)

            Return ds.Tables(0)
        End Function
        Public Sub FillAssociate(ByVal cboComm As DropDownList, ByVal AssoType As String, Optional ByVal strNoneItem As String = "")
            Dim strQry As String
            Dim ds As DataSet
            strQry = " Select pRowID As CommunityID, DisplayName As CommunityName " & _
                    " From AssoHeader where AssociateTypeID = '" & Trim(AssoType) & "' "
            If Trim(strNoneItem) <> "" Then
                strQry &= " UNION Select '' As CommunityID, '" & Trim(strNoneItem) & "' As CommunityName "
            End If
            strQry &= " Order By CommunityName "

            ds = CommonFxn.GetData(strQry)
            FillDropDown(cboComm, ds.Tables(0))
        End Sub

        Public Sub FillAssociateAddress(ByVal cboComm As DropDownList, ByVal AssoType As String, ByVal AssoID As String, Optional ByVal strFilter As String = "", Optional ByVal strNoneItem As String = "", Optional ByVal strSelect As String = "")
            Dim dtG As DataTable
            dtG = FillAssociateAddress(AssoType, AssoID, strFilter, strNoneItem, strSelect)
            FillDropDown(cboComm, dtG, 1)
        End Sub
        Public Sub FillAssociateFactory(ByVal cboComm As DropDownList, ByVal AssoType As String, ByVal AssoID As String, Optional ByVal strFilter As String = "", Optional ByVal strNoneItem As String = "", Optional ByVal strSelect As String = "")
            Dim dtG As DataTable
            dtG = FillAssociateFactory(AssoType, AssoID, strFilter, strNoneItem, strSelect)
            FillDropDown(cboComm, dtG, 1)
        End Sub
        Public Function FillAssociateFactory(ByVal AssoType As String, ByVal AssoID As String, Optional ByVal strFilter As String = "", Optional ByVal strNoneItem As String = "", Optional ByVal strSelect As String = "") As DataTable
            Dim strQry As String
            Dim ds As DataSet
            strQry = "Select '' As ReturnValues, '--Not Selected--' as Vendor Union Select pRowID As ReturnValues, ISNULL(DisplayName,'') as Vendor " & _
                     " From AssoHeader Where AssociateTypeID = " & Trim(AssoType) & " and recEnable = 1 "

            ds = CommonFxn.GetData(strQry)
            Return ds.Tables(0)
        End Function
        Public Function FillAssociateAddress(ByVal AssoType As String, ByVal AssoID As String, Optional ByVal strFilter As String = "", Optional ByVal strNoneItem As String = "", Optional ByVal strSelect As String = "") As DataTable
            Dim strQry As String
            Dim ds As DataSet
            strQry = " Select pRowID, " & IIf(Trim(strSelect) = "", "DisplayName", strSelect) & " As DisplayName " & _
                    " From AssoAddress where AssoMainID = '" & Trim(AssoType) & "' And AssoID  = '" & Trim(AssoID) & "' "
            If Trim(strFilter) <> "" Then
                strQry &= " And " & strFilter
            End If
            If Trim(strNoneItem) <> "" Then
                strQry &= " UNION Select '' As pRowID, '" & Trim(strNoneItem) & "' As DisplayName "
            End If
            strQry &= " Order By DisplayName "

            ds = CommonFxn.GetData(strQry)
            Return ds.Tables(0)
        End Function

        Public Function FillAssociateContact(ByVal AssoType As String, ByVal AssoID As String, Optional ByVal strNoneItem As String = "", Optional ByVal strIncludeContact As String = "", Optional ByVal strWhere As String = "") As DataTable
            Dim strQry As String
            Dim ds As DataSet

            strWhere &= IIf(Trim(strWhere) = "", "", " And ") & "ac.recEnable=1"
            strQry = " Select ac.DisplayName, ac.pRowID, 1 as recType " & _
                " From AssoContact ac where ac.AssoMainID = '" & Trim(AssoType) & "' " & _
                " And ac.AssoID  = '" & Trim(AssoID) & "' "

            If strIncludeContact <> "" Then
                strQry &= " And ( (" & strWhere & ") Or ac.pRowID='" & Trim(strIncludeContact) & "') "
            Else
                strQry &= " And (" & strWhere & ") "
            End If

            If Trim(strNoneItem) <> "" Then
                strQry &= " UNION Select '" & Trim(strNoneItem) & "' As DisplayName, '' As pRowID, 0 as recType "
            End If
            strQry &= " Order By recType, DisplayName "

            ds = CommonFxn.GetData(strQry)
            Return ds.Tables(0)
        End Function
        Public Sub FillAssociateContact(ByVal cboComm As DropDownList, ByVal AssoType As String, ByVal AssoID As String, Optional ByVal strNoneItem As String = "", Optional ByVal strIncludeContact As String = "", Optional ByVal strWhere As String = "")
            Dim dtG As DataTable
            dtG = FillAssociateContact(AssoType, AssoID, strNoneItem, strIncludeContact, strWhere)
            FillDropDown(cboComm, dtG, 0)
        End Sub

        Public Function FillAssociateAlliances(ByVal AssoType As String, ByVal AssoID As String, Optional ByVal strNoneItem As String = "", Optional ByVal strIncludeContact As String = "", Optional ByVal strWhere As String = "") As DataTable
            Dim strQry As String
            Dim ds As DataSet

            strQry = "Select AHdr.DisplayName, AHdr.pRowID, 1 as recType from AssoHeader AHdr inner join AssoAlliances AA on " & _
                " AA.AllianceID=Ahdr.pRowId and AA.AssoID='" & Trim(AssoID) & "' and Ahdr.recEnable=1"
            If Trim(strNoneItem) <> "" Then
                strQry &= " UNION Select '" & Trim(strNoneItem) & "' As DisplayName, '' As pRowID, 0 as recType "
            End If
            strQry &= " Order By recType, DisplayName "

            ds = CommonFxn.GetData(strQry)
            Return ds.Tables(0)
        End Function
        Public Sub FillAssociateAlliances(ByVal cboComm As DropDownList, ByVal AssoType As String, ByVal AssoID As String, Optional ByVal strNoneItem As String = "", Optional ByVal strIncludeContact As String = "", Optional ByVal strWhere As String = "")
            Dim dtG As DataTable
            dtG = FillAssociateAlliances(AssoType, AssoID, strNoneItem, strIncludeContact, strWhere)
            FillDropDown(cboComm, dtG, 0)
        End Sub
        Public Function FillHTMLComboAssociateContact(ByVal strComboName As String, ByVal AssoType As String, ByVal AssoID As String, ByVal strSelectedValue As String, ByVal Editable As Boolean, Optional ByVal strComboOnChange As String = "", Optional ByVal strNoneItem As String = "", Optional ByVal strIncludeContact As String = "", Optional ByVal strWidth As String = "100%", Optional ByVal strWhere As String = "") As String
            Dim dtG As DataTable
            dtG = FillAssociateContact(AssoType, AssoID, strNoneItem, strIncludeContact)
            FillHTMLComboAssociateContact = BuildHTMLCombo(dtG, strComboName, strSelectedValue, strComboOnChange, 0, Editable, strWidth)
        End Function

        Public Function FillCustomerDepartment(ByVal AssoID As String, Optional ByVal strNoneItem As String = "", Optional ByVal strWhere As String = "", Optional ByVal blnForUser As Boolean = False) As DataTable
            Dim strQry As String
            Dim ds As DataSet
            strQry = " Select d.MainDescr As DeptName, a.pRowID, 1 As recType " & _
                " From AssoDepartment a " & _
                " Inner Join GenMst d On d.pGenRowID = a.DeptID " & _
                " Where a.AssoID = '" & Trim(AssoID) & "' "
            If blnForUser Then
                strQry &= " And a.pRowID in " & _
                    "                  ( Select ta.DeptID From TeamAssociate ta" & _
                    "                       Inner join SubTeamDtl sd on sd.SubTeamHdrID = ta.SubTeamID " & _
                    "                       Where ta.AssoID = a.AssoID And ta.DeptID = a.pRowID " & _
                    "                               And sd.UserID = '" & CommonFxn.User.ID & "' " & _
                    "                   ) "
            End If

            If strWhere <> "" Then
                strQry &= " And ( a.recEnable=1 Or a.pRowID='" & Trim(strWhere) & "') "
            End If

            If Trim(strNoneItem) <> "" Then
                strQry &= " UNION Select '" & Trim(strNoneItem) & "' As DeptName, '' As pRowID, 0 As recType "
            End If
            strQry &= " Order By recType, DeptName "

            ds = CommonFxn.GetData(strQry)
            Return ds.Tables(0)
        End Function
        Public Sub FillCustomerDepartment(ByVal cboComm As DropDownList, ByVal AssoID As String, Optional ByVal strNoneItem As String = "", Optional ByVal strWhere As String = "", Optional ByVal blnForUser As Boolean = False)
            Dim dtG As DataTable
            dtG = FillCustomerDepartment(AssoID, strNoneItem, strWhere, blnForUser)
            FillDropDown(cboComm, dtG, 0)
        End Sub
        Public Function FillHTMLComboCustomerDepartment(ByVal strComboName As String, ByVal AssoID As String, ByVal strSelectedValue As String, ByVal Editable As Boolean, Optional ByVal strComboOnChange As String = "", Optional ByVal strNoneItem As String = "", Optional ByVal strWhere As String = "", Optional ByVal blnForUser As Boolean = False, Optional ByVal strWidth As String = "100%") As String
            Dim dtG As DataTable
            dtG = FillCustomerDepartment(AssoID, strNoneItem, strWhere, blnForUser)
            FillHTMLComboCustomerDepartment = BuildHTMLCombo(dtG, strComboName, strSelectedValue, strComboOnChange, 0, Editable, strWidth)
        End Function

        Public Function FillSubTeam(ByVal strTeamType As String, Optional ByVal strTeamID As String = "", Optional ByVal strAssoID As String = "", Optional ByVal strUserID As String = "", Optional ByVal strNoneItem As String = "", Optional ByVal strWhere As String = "") As DataTable
            Dim strQry As String
            Dim ds As DataSet

            strQry = " Select sh.UserName As TeamDescr, sh.pRowID As TeamID, 1 As recType " & _
                " From SubTeamHeader sh "
            If Trim(strTeamID) <> "" Then
                strQry &= " Inner Join TeamDtl td On td.SubTeamID = sh.pRowID And td.TeamHdrID = '" & strTeamID & "' "
            End If

            strQry &= " Where sh.UserType in (" & strTeamType & ") "

            If Trim(strWhere) <> "" Then strQry &= " And " & Trim(strWhere)

            If InStr("--01--03--", strTeamType) > 0 And Trim(strAssoID) <> "" Then
                strQry &= " And sh.pRowID in (Select ta.SubTeamID from TeamAssociate ta " & _
                    " Where ta.AssoMainID = '" & IIf(strTeamType = "03", "02", "01") & "' " & _
                    "       And ta.SubTeamID = sh.pRowID And ta.AssoID = '" & Trim(strAssoID) & "' ) "
            End If

            If Trim(strUserID) <> "" Then
                strQry &= " And sh.pRowID in (Select sd.SubTeamHdrID From SubTeamDtl sd " & _
                    " Where sd.SubTeamHdrID = sh.pRowID And sd.UserID = '" & Trim(strUserID) & "' ) "
            End If

            If Trim(strNoneItem) <> "" Then
                strQry &= " UNION Select '" & Trim(strNoneItem) & "', '', 0 As recType "
            End If
            strQry &= " Order By recType, TeamDescr "

            ds = CommonFxn.GetData(strQry)
            Return ds.Tables(0)
        End Function
        Public Sub FillSubTeam(ByVal cboComm As DropDownList, ByVal strTeamType As String, Optional ByVal strTeamID As String = "", Optional ByVal strAssoID As String = "", Optional ByVal strUserID As String = "", Optional ByVal strNoneItem As String = "", Optional ByVal strWhere As String = "")
            Dim dtG As DataTable
            dtG = FillSubTeam(strTeamType, strTeamID, strAssoID, strUserID, strNoneItem, strWhere)
            FillDropDown(cboComm, dtG, 0)
        End Sub
        Public Function FillHTMLComboSubTeam(ByVal strComboName As String, ByVal strTeamType As String, ByRef intTeamCount As Integer, ByVal strSelectedValue As String, ByVal Editable As Boolean, Optional ByVal strComboOnChange As String = "", Optional ByVal strTeamID As String = "", Optional ByVal strAssoID As String = "", Optional ByVal strUserID As String = "", Optional ByVal strNoneItem As String = "", Optional ByVal strWhere As String = "", Optional ByVal strWidth As String = "100%") As String
            Dim dtG As DataTable
            dtG = FillSubTeam(strTeamType, strTeamID, strAssoID, strUserID, strNoneItem, strWhere)
            intTeamCount = dtG.Rows.Count
            FillHTMLComboSubTeam = BuildHTMLCombo(dtG, strComboName, strSelectedValue, strComboOnChange, 0, Editable, strWidth)
        End Function

        Public Sub FillEnableSubTeamMembers(ByVal cboComm As DropDownList, ByVal strSubTeamID As String, Optional ByVal strUserID As String = "", Optional ByVal strNoneItem As String = "", Optional ByVal strIncludeMember As String = "")
            Dim dt0 As DataTable
            dt0 = FillEnableSubTeamMembers(strSubTeamID, strUserID, strNoneItem, strIncludeMember)
            FillDropDown(cboComm, dt0)
        End Sub

        Public Function FillEnableSubTeamMembers(ByVal strSubTeamID As String, Optional ByVal strUserID As String = "", Optional ByVal strNoneItem As String = "", Optional ByVal strIncludeMember As String = "") As DataTable
            Dim strQry As String
            Dim ds As DataSet

            strQry = " SELECT v.pRowID, v.UserName " & _
                 " FROM ( " & _
                 "      SELECT sd.pRowID, sd.UserName, 1 As recType " & _
                 "      FROM SubTeamDetail sd " & _
                 "      INNER JOIN UserMaster UMst on UMst.pUserID = sd.UserID " & _
                 "      WHERE sd.SubTeamHdrID = '" & strSubTeamID & "' "
            If Trim(strUserID) <> "" Then strQry &= " And sd.UserID = '" & strUserID & "' "
            strQry &= "     AND (UMst.recEnable=1 " & IIf(strIncludeMember <> "", " OR sd.pRowID in ('" & Replace(Trim(strIncludeMember), ",", "','") & "') ", "") & " ) "

            If Trim(strNoneItem) <> "" Then
                strQry &= " UNION SELECT '' As pRowID, '" & Trim(strNoneItem) & "' As UserName, 0 As recType "
            End If
            strQry &= " )v "
            strQry &= " ORDER BY v.recType, v.UserName "

            ds = CommonFxn.GetData(strQry)
            Return ds.Tables(0)
        End Function

        Public Sub FillSubTeamMembers(ByVal cboComm As DropDownList, ByVal strSubTeamID As String, Optional ByVal strUserID As String = "", Optional ByVal strNoneItem As String = "")
            Dim dt0 As DataTable
            dt0 = FillSubTeamMembers(strSubTeamID, strUserID, strNoneItem)
            FillDropDown(cboComm, dt0)
        End Sub

        Public Function FillSubTeamMembers(ByVal strSubTeamID As String, Optional ByVal strUserID As String = "", Optional ByVal strNoneItem As String = "") As DataTable
            Dim strQry As String
            Dim ds As DataSet

            strQry = " SELECT sd.pRowID, sd.UserName, 1 As recType " & _
                 " FROM SubTeamDetail sd " & _
                 " WHERE sd.SubTeamHdrID = '" & strSubTeamID & "' "
            If Trim(strUserID) <> "" Then strQry &= " And sd.UserID = '" & strUserID & "' "

            If Trim(strNoneItem) <> "" Then
                strQry &= " UNION SELECT '' As pRowID, '" & Trim(strNoneItem) & "' As UserName, 0 As recType "
            End If
            strQry &= " ORDER BY recType, UserName "

            ds = CommonFxn.GetData(strQry)
            Return ds.Tables(0)
        End Function

        Public Sub FillContactList(ByVal cboCont As DropDownList, Optional ByVal strAddressType As String = "", Optional ByVal strNoneItem As String = "", Optional ByVal blnShowAddressType As Boolean = False)
            Dim strQry As String
            Dim ds As DataSet

            If Trim(CommonFxn.User.ContactID) = "" Or (Trim(strAddressType) <> "" And strAddressType <> CommonFxn.User.UserPreferences("ContactTypeName")) Then
                strQry = " Select ad.pRowID As ContactID, "
                If blnShowAddressType Then
                    strQry &= " (Case ISNULL(sys.SubDescr,'') When '' Then '' Else ISNULL(sys.SubDescr,'') +': ' End) + ad.DisplayName As ContactName "
                Else
                    strQry &= " ad.DisplayName As ContactName "
                End If
                strQry &= " From AssoAddress ad " & _
                    " Left Join sysData22 sys on sys.GenID='33' and sys.MainID=ad.AssoType and sys.SubID=ad.AddrType " & _
                    " Where ad.AssoType = '04'"
                If Trim(strAddressType) <> "" Then strQry &= " And ad.AddrType = '" & Trim(strAddressType) & "' "
            Else
                strQry = " Select '" & Trim(CommonFxn.User.ContactID) & "' As ContactID, " & _
                    " '" & Trim(CommonFxn.User.ContactName) & "' As ContactName "
            End If
            If Trim(strNoneItem) <> "" Then
                strQry &= " UNION Select '' As ContactID, '" & Trim(strNoneItem) & "' As ContactName "
            End If
            strQry &= " Order By ContactName "

            ds = CommonFxn.GetData(strQry)
            FillDropDown(cboCont, ds.Tables(0))
        End Sub
        Public Function GetAssociateCount(ByVal strCommunity As String, Optional ByVal strAddrType As String = "") As Int16
            Dim strFilter As String
            strFilter = "AssoID = '" & strCommunity & "' "
            If Trim(strAddrType) <> "" Then
                strFilter &= " And AddrType = '" & strAddrType & "'"
                If Trim(CommonFxn.User.ContactID) <> "" And CommonFxn.User.UserPreferences("ContactType") = strAddrType Then
                    strFilter &= " And pRowID = '" & Trim(CommonFxn.User.ContactID) & "' "
                End If
            End If

            GetAssociateCount = RetrieveInfo("AssoAddress", strFilter, "Count(*)")
        End Function
        Public Function GetGenMstCount(ByVal strGenID As String, Optional ByVal strCommunity As String = "") As Int16
            Dim strFilter As String
            strFilter = " GenID = '" & strGenID & "' "
            If Trim(strCommunity) <> "" Then
                strFilter &= " chrVal3 = '" & strCommunity & "' "
            End If

            GetGenMstCount = RetrieveInfo("GenMst", strFilter, "Count(*)")
        End Function
#End Region

#Region " Holiday related functions "
        Public Function GetWorkingDay(ByVal strSomeDate As String, Optional ByVal iDtFormat As Int16 = 0, Optional ByVal intWorkingDay As Integer = -1) As String
            Dim dtSomeDate As Date
            dtSomeDate = CommonFxn.DateCheck.GetStringToDate(strSomeDate, iDtFormat)
            If IsDBNull(dtSomeDate) Then Return ""

            dtSomeDate = GetWorkingDay(dtSomeDate, intWorkingDay)
            strSomeDate = CommonFxn.DateCheck.DateToString(dtSomeDate, iDtFormat)
            Return strSomeDate
        End Function
        Public Function GetWorkingDay(ByVal dtSomeDate As Object, Optional ByVal intWorkingDay As Integer = -1) As Object
            If IsDBNull(dtSomeDate) Then Return ""
            While Trim(IsHoliday(dtSomeDate)) <> ""
                dtSomeDate = dtSomeDate.AddDays(intWorkingDay)
            End While
            Return dtSomeDate
        End Function
        Public Function IsHoliday(ByVal strSomeDate As String, ByVal iDtFormat As Int16) As String
            Dim dtSomeDate As Date
            dtSomeDate = CommonFxn.DateCheck.GetStringToDate(strSomeDate, iDtFormat)
            If IsDBNull(dtSomeDate) Then Return ""
            Return IsHoliday(dtSomeDate)
        End Function
        Public Function IsHoliday(ByVal dtSomeDate As Object) As String
            Dim intWeekNo As Integer
            Dim strHolidayDescr As String

            If IsDBNull(dtSomeDate) Then Return ""

            ' -- Check If Weekly-off ---------------------------------------------------------
            intWeekNo = dtSomeDate.DayOfWeek
            If Val(Mid(CommonFxn.Company.Company.Item("WeeklyOff"), intWeekNo + 1, 1)) = 1 Then Return Format(dtSomeDate, "dddd")
            ' --------------------------------------------------------------------------------

            ' -- Check If Holiday ------------------------------------------------------------
            strHolidayDescr = RetrieveInfo("CompanyHoliday", "HolidayDt = '" & Format(dtSomeDate, "dd/MMM/yyyy") & "' ", "HolidayDescr")
            Return strHolidayDescr
            ' --------------------------------------------------------------------------------
        End Function
#End Region

#Region " Data Retrieval "
        Public Function RetrieveInfo(ByVal strTableName As String, ByVal strFilter As String, ByVal strFieldName As String, Optional ByVal blnTopRow As Boolean = False, Optional ByVal strOrderBy As String = "") As String
            Dim intLoop As Integer
            Dim strQry, strReturnString As String
            Dim ds As DataSet

            If Trim(strFieldName) = "" Then Return ""

            strQry = " Select " & strFieldName
            If Trim(strTableName) <> "" Then strQry &= " From " & strTableName & " "
            If Trim(strFilter) <> "" Then strQry &= " Where " & strFilter & " "
            If Trim(strOrderBy) <> "" Then strQry &= " Order by " & strOrderBy & " "
            ds = CommonFxn.GetData(strQry)
            If ds.Tables(0).Rows.Count = 0 Then Return ""

            If blnTopRow Then Return Trim(ds.Tables(0).Rows(0).Item(intLoop))

            strReturnString = ""
            For intLoop = 0 To ds.Tables(0).Columns.Count - 1
                strReturnString &= IIf(Trim(strReturnString) = "", "", "|") & Trim(ds.Tables(0).Rows(0).Item(intLoop))
            Next
            Return strReturnString
        End Function
        Public Function SetValueToDataRow(ByRef drE As DataRow, ByVal strFieldName As String, ByVal strObjectValue As Object, ByVal blnDirty As Boolean, Optional ByVal strDataType As String = "", Optional ByVal iDFormat As Int16 = 0) As Boolean
            Try
                If strDataType = "D" Then
                    Dim strObjVal As String
                    strObjVal = CommonFxn.DateCheck.GetNearestDate(strObjectValue, iDFormat)
                    If Not IsDBNull(drE.Item(strFieldName)) And strObjVal = "Null" Then
                        drE.Item(strFieldName) = DBNull.Value
                        Return True
                    ElseIf IsDBNull(drE.Item(strFieldName)) And strObjVal <> "Null" Then
                        drE.Item(strFieldName) = strObjVal
                        Return True
                    ElseIf Not IsDBNull(drE.Item(strFieldName)) And strObjVal <> "Null" Then
                        If drE.Item(strFieldName) <> strObjVal Then
                            drE.Item(strFieldName) = strObjVal
                            Return True
                        End If
                    End If
                ElseIf strDataType = "C" Then
                    If Trim(drE.Item(strFieldName)) <> Trim(strObjectValue) Then
                        drE.Item(strFieldName) = strObjectValue
                        Return True
                    End If
                ElseIf strDataType = "N" Then
                    If Val(drE.Item(strFieldName)) <> Val(strObjectValue) Then
                        drE.Item(strFieldName) = strObjectValue
                        Return True
                    End If
                Else
                    If IsDBNull(drE.Item(strFieldName)) Then
                        drE.Item(strFieldName) = strObjectValue
                        Return True
                    Else
                        If Trim(drE.Item(strFieldName)) <> Trim(strObjectValue) Then
                            drE.Item(strFieldName) = strObjectValue
                            Return True
                        End If
                    End If
                End If

            Catch ex As Exception
                blnDirty = False
            End Try
            Return blnDirty
        End Function

        'Public Function SetValueToDataRowX(ByRef drE As DataRow, ByVal strFieldName As String, ByVal strObjectValue As Object, ByVal blnDirty As Boolean, Optional ByVal strDataType As String = "") As Boolean
        '    Try
        '        If strDataType = "D" Then
        '            Dim strObjVal As String
        '            strObjVal = CommonFxn.DateCheck.GetNearestDate(strObjectValue)
        '            If Not IsDBNull(drE.Item(strFieldName)) And strObjVal = "Null" Then
        '                drE.Item(strFieldName) = DBNull.Value
        '                Return True
        '            ElseIf IsDBNull(drE.Item(strFieldName)) And strObjVal <> "Null" Then
        '                drE.Item(strFieldName) = strObjVal
        '                Return True
        '            ElseIf Not IsDBNull(drE.Item(strFieldName)) And strObjVal <> "Null" Then
        '                If drE.Item(strFieldName) <> strObjVal Then
        '                    drE.Item(strFieldName) = strObjVal
        '                    Return True
        '                End If
        '            End If
        '        ElseIf strDataType = "C" Then
        '            If Trim(drE.Item(strFieldName)) <> Trim(strObjectValue) Then
        '                drE.Item(strFieldName) = strObjectValue
        '                Return True
        '            End If
        '        Else
        '            If Trim(drE.Item(strFieldName)) <> Trim(strObjectValue) Then
        '                drE.Item(strFieldName) = strObjectValue
        '                Return True
        '            End If
        '        End If

        '    Catch ex As Exception
        '        blnDirty = False
        '    End Try
        '    Return blnDirty
        'End Function
        Public Function IsDataSingle(ByRef dt00 As DataTable, ByVal strFieldName As String, ByVal strFieldType As String, Optional ByVal strRowFilter As String = "1=1") As Boolean
            Dim intLoop As Integer
            Dim strValue1, strValue2 As String
            Dim dr00() As DataRow

            If IsNothing(dt00) Then Return True
            If dt00.Rows.Count < 2 Then Return True

            If strFieldType = "N" Then
                Return dt00.Compute("Avg(" & strFieldName & ")", strRowFilter) = dt00.Rows(0).Item(strFieldName)
            ElseIf strFieldType = "D" Then
                strValue1 = CommonFxn.DateCheck.DateToString(dt00.Compute("Min(" & strFieldName & ")", strRowFilter), 1)
                strValue2 = CommonFxn.DateCheck.DateToString(dt00.Compute("Max(" & strFieldName & ")", strRowFilter), 1)
                Return strValue1 = strValue2
            End If

            strValue1 = "" : strValue2 = ""
            dr00 = dt00.Select(strRowFilter)
            For intLoop = 0 To dr00.Length - 1
                If intLoop > 0 And strValue1 <> dr00(intLoop).Item(strFieldName) Then Return False
                strValue1 = dr00(intLoop).Item(strFieldName)
            Next
            Return True
        End Function
        Public Function ComputeDataTable(ByVal dtSome As DataTable, ByVal Expression As String, ByVal Filter As String) As Double
            Dim dblSome As Object
            dblSome = dtSome.Compute(Expression, Filter)
            If IsDBNull(dblSome) Then dblSome = 0

            Return Val(dblSome)
        End Function
        Public Function ComputeDataTable(ByVal dtSome As DataTable, ByVal Field As String) As String
            Dim dtData As DataTable
            Dim intLoop As Integer
            Dim strValue1, strValue2 As String

            strValue1 = ""
            dtData = dtSome.DefaultView.ToTable(True, Field)
            For intLoop = 0 To dtData.Rows.Count - 1
                strValue2 = Trim(dtData.Rows(intLoop).Item(Field))
                If strValue2 <> "" And InStr(strValue1, "|" & strValue2 & "|") < 1 Then
                    strValue1 &= "|" & strValue2 & "|"
                End If
            Next

            strValue1 = Replace(Replace(strValue1, "||", ", "), "|", "")

            Return Trim(strValue1)
        End Function
        Public Function ComputeDataTableDate(ByVal dtSome As DataTable, ByVal Expression As String, ByVal Filter As String, Optional ByVal iDtFormat As Integer = -1) As String
            Dim objSome As Object
            If iDtFormat < 0 Then iDtFormat = intDtFormat
            objSome = dtSome.Compute(Expression, Filter)
            Return CommonFxn.DateCheck.DateToString(objSome, iDtFormat)
        End Function
#End Region

#Region " Mapping via Fuzzy Logic "
        Public Function MapGenDef(ByVal strGenID As String, ByVal strGenDescr As String) As String
            Dim strMapQry, strReturnValue As String
            Dim dsMap0 As DataSet

            strReturnValue = "|!|"
            ' -- Verify, if Mapped -----------------------------------------------
            If Trim(strGenDescr) = "" Then Return strReturnValue
            ' --------------------------------------------------------------------

            ' ================== Build Query ====================================================
            strMapQry = " Select fk0.pGenRowID as MappedID, fk0.MainDescr As MappedDescr " & _
                " From GenMst fk0 " & _
                " Where fk0.GenID = '" & Trim(strGenID) & "' " & _
                "       And ( dbo.GetFuzzyDescr(fk0.MainDescr) " & _
                "                   = dbo.GetFuzzyDescr('" & Replace(Trim(strGenDescr), "'", "''") & "') " & _
                "           Or dbo.GetFuzzyDescr(fk0.Abbrv) " & _
                "                   = dbo.GetFuzzyDescr('" & Replace(Trim(strGenDescr), "'", "''") & "') " & _
                "           ) "
            ' --------------------------------------------------------------------
            dsMap0 = CommonFxn.GetData(strMapQry)
            ' ===================================================================================


            If dsMap0.Tables(0).Rows.Count > 0 Then
                strReturnValue = dsMap0.Tables(0).Rows(0).Item("MappedDescr") _
                    & strReturnValue & dsMap0.Tables(0).Rows(0).Item("MappedID")
            End If
            Return strReturnValue
        End Function
        Public Function SaveGenDef(ByVal strGenID As String, ByVal strGenDescr As String, ByVal strMainDescr As String, ByRef strpGenRowID As String, Optional ByVal strGenOptID As String = "301085") As Boolean
            Dim strMapQry, strMainID As String
            Dim dsMap0 As DataSet

            ' --- If User has rights ----------------------------------------------
            If Not CommonFxn.GetOption(Mid(strGenOptID, 1, 6) & "001", strGenID & "|") Then Return False
            ' ---------------------------------------------------------------------

            ' -- Server side validations ------------------------------------------
            ' Not Blank
            If Trim(strMainDescr) = "" Then
                MessageString = strGenDescr & " cannot be blank!"
                Return False
            End If

            ' Unique
            strMapQry = " Select pGenRowID From GenMst " & _
                " Where GenID = '" & strGenID & "' And pGenRowID <> '" & strpGenRowID & "' " & _
                " And MainDescr = '" & Replace(Trim(strMainDescr), "'", "''") & "' "
            dsMap0 = CommonFxn.GetData(strMapQry)

            If dsMap0.Tables(0).Rows.Count > 0 Then
                strpGenRowID = dsMap0.Tables(0).Rows(0).Item("pGenRowID")
                Return True
            End If
            ' ---------------------------------------------------------------------

            ' --- Connect to Database ---------------------------------------------
            If CommonFxn.ExecuteQuery("Begin Tran") < 0 Then
                MessageString = "Could not connect to database, please Contact Administrator !"
                Return False
            End If
            ' ---------------------------------------------------------------------

            ' --- Generate IDs ----------------------------------------------------
            strMapQry = "Select ISNULL(Max(pGenrowID),0) as pGenRowID From GenMst where LOCID = '" & CommonFxn.ApplicationValues.Item("Location") & "'"
            dsMap0 = CommonFxn.GetData(strMapQry)
            strpGenRowID = CommonFxn.ApplicationValues.Item("Location") & Format(Val(Mid(dsMap0.Tables(0).Rows(0).Item("pGenRowID"), 4)) + 1, "0000000")

            strMapQry = "Select ISNULL(Max(MainID),0) as MainID from GenMst where GenID = '010' and LOCID = '" & CommonFxn.ApplicationValues.Item("Location") & "' "
            dsMap0 = CommonFxn.GetData(strMapQry)
            strMainID = CommonFxn.ApplicationValues.Item("Location") & Format(Val(Mid(dsMap0.Tables(0).Rows(0).Item("MainID"), 4)) + 1, "0000000")
            ' ---------------------------------------------------------------------

            ' --- Inser Color -----------------------------------------------------
            strMapQry = " Insert into GenMst(pGenRowID, LocID, GenID, MainID, SubID, " & _
                  " Abbrv, MainDescr, recEnable, recDirty, recUser ) " & _
                  " Values ( '" & strpGenRowID & "', " & _
                  " '" & CommonFxn.ApplicationValues.Item("Location") & "', '" & strGenID & "', " & _
                  " '" & strMainID & "', '', " & _
                  " '" & Replace(Trim(strMainDescr), "'", "''") & "', '" & Replace(Trim(strMainDescr), "'", "''") & "', " & _
                  " 1, 1, '" & CommonFxn.User.ID & "' )"
            If CommonFxn.ExecuteQuery(strMapQry, "010" & "|" & strpGenRowID, "Insertion", "General Master") < 0 Then
                CommonFxn.ExecuteQuery("Rollback Tran")
                MessageString = "Could not insert the record in General Master Table"
                Return False
            End If
            ' ---------------------------------------------------------------------
            CommonFxn.ExecuteQuery("Commit Tran")

            Return True
        End Function
#End Region

#Region " DataTable to Text file "
        Public Function MakeHashFile(ByVal dtTemp As DataTable, ByVal FileName As String, ByVal TgtFolder As String, Optional ByVal FieldDelimiter As String = vbTab, Optional ByVal FileExtention As String = ".txt", Optional ByVal PutFieldName As Boolean = False) As String
            Dim EdiFile As String, strLine As String
            Dim fw As System.IO.StreamWriter, i, j As Integer

            EdiFile = FileName & FileExtention
            fw = System.IO.File.CreateText(TgtFolder & EdiFile)

            If PutFieldName Then
                strLine = ""
                For i = 0 To dtTemp.Columns.Count - 1
                    If UCase(Left(dtTemp.Columns(i).ColumnName, 3)) <> "_H_" Then
                        strLine &= IIf(strLine = "", "", FieldDelimiter) & Replace(Trim(dtTemp.Columns(i).ColumnName), "_", " ")
                    End If
                Next
                fw.WriteLine(strLine)
            End If

            For j = 0 To dtTemp.Rows.Count - 1
                strLine = ""
                For i = 0 To dtTemp.Columns.Count - 1
                    If UCase(Left(dtTemp.Columns(i).ColumnName, 3)) <> "_H_" Then
                        strLine &= IIf(strLine = "", "", FieldDelimiter) & Trim(dtTemp.Rows(j).Item(i))
                    End If
                Next
                fw.WriteLine(strLine)
            Next
            fw.Close()
            MakeHashFile = EdiFile
        End Function
#End Region

#Region " Get Columns for Reports "
        Public Function GetUserColumn(ByVal strReportID As String, Optional ByRef OrderByString As String = "", Optional ByVal strURepID As String = "", Optional ByVal strReportOption As String = "", Optional ByVal strUserID As String = "", Optional ByVal LoadAll As Boolean = False, Optional ByVal blnShowCommercialInfo As Boolean = True) As DataTable
            Dim strView, strView1, StrQry, strSql As String
            Dim blnUserConfig As Boolean
            Dim ds As DataSet
            Dim intLoop As Integer

            RepFxn = New ReportFxn(CommonFxn)

            strView = "" : strView1 = "" : StrQry = "" : strSql = "" : OrderByString = ""
            If Trim(strUserID) = "" Then strUserID = CommonFxn.User.ID

            ' ----- To Check Whether Report Is Configured Or Not ----------------------
            If Trim(strURepID) <> "" Then
                blnUserConfig = RepFxn.RetrieveInfo("userRepColumn", "RepID = '" & strReportID & "' And URepID = '" & strURepID & "' ", "Count(*)") > 0
            Else
                blnUserConfig = RepFxn.RetrieveInfo("userRepConfig", "RepID = '" & strReportID & "' And UserID = '" & strUserID & "' ", "Count(*)") > 0
                If Not blnUserConfig And Trim(CommonFxn.Company.Company.Item("DefaultSettingUserID")) <> "" And strUserID <> Trim(CommonFxn.Company.Company.Item("DefaultSettingUserID")) Then
                    strUserID = Trim(CommonFxn.Company.Company.Item("DefaultSettingUserID"))
                    blnUserConfig = RepFxn.RetrieveInfo("userRepConfig", "RepID = '" & strReportID & "' And UserID = '" & strUserID & "' ", "Count(*)") > 0
                End If
            End If
            ' -------------------------------------------------------------------------
            '' strUserID = Trim(CommonFxn.Company.Company.Item("DefaultSettingUserID"))
            ' --------- Build Column View ---------------------------------------------
            If strReportID = "217" OrElse strReportID = "217PO" OrElse strReportID = "MIS217ITEM" Then               ' PO Tracking
                strView = "( "
                strView &= " Select RepID, ColumnNo, ColumnName, " & _
                    " IsDefault, FieldName, FieldType, FieldPrecision, FieldFormula, FieldWidth, FieldWrap, " & _
                     " " & IIf(CommonFxn.GetValidationValue(53) > 0, "TotalFormula", "0 ") & " As TotalFormula," & _
                    " " & IIf(CommonFxn.GetValidationValue(53) > 0, "FormulaField", " '' ") & " As FormulaField, " & _
                    " ISNULL(FormulaTypeDs,'') As FormulaTypeDs, ISNULL(TableColumn,'') As TableColumn, ISNULL(TableJoin,'') As TableJoin, " & _
                    " ShowCommercialInfo, recOrderBy,IsNull(LinkOpen,'') As LinkOpen " & _
                    " From sysRepConfig Where RepID = '" & strReportID & "' "

                strView &= " UNION SELECT '" & strReportID & "' As RepID, " & _
                    " '011~'+pGenRowID+'~01' As ColumnNo, MainDescr +' - ' +(Case When numVal3=2 Then 'Submission ' Else 'Start ' End) +'Target Date' As ColumnName, " & _
                    " 0 As IsDefault, " & _
                    " 'StartTGT_'+pGenRowID As FieldName, 'D' FieldType, 0 As FieldPrecision, 0 As FieldFormula, 12 As FieldWidth, 0 As FieldWrap, 0 As TotalFormula, '' As FormulaField, " & _
                    " '" & IIf(strReportID = "MIS217ITEM", "89~30~00", "") & "' As FormulaTypeDs, '' As TableColumn, '' As TableJoin, 0 As ShowCommercialInfo, 0 As recOrderBy,'' AS LinkOpen " & _
                    " From GenMst Where GenID = '045' And recEnable = 1 And numVal3 in(2,3) "

                strView &= " UNION SELECT '" & strReportID & "' As RepID, " & _
                    " '011~'+pGenRowID+'~02' As ColumnNo, MainDescr +' - ' +(Case When numVal3=2 Then 'Approval ' When numVal3=3 Then 'Completion ' Else '' End) +'Target Date' As ColumnName, " & _
                    " (Case LocID When 'SYS' Then 1 Else 0 End) As IsDefault, " & _
                    " 'TGT_'+pGenRowID As FieldName, 'D' FieldType, 0 As FieldPrecision, 0 As FieldFormula, 12 As FieldWidth, 0 As FieldWrap, " & _
                    " 0 As TotalFormula, '' As FormulaField,  '" & IIf(strReportID = "MIS217ITEM", "89~30~00", "") & "' As FormulaTypeDs, '' As TableColumn, '' As TableJoin, 0 As ShowCommercialInfo, 0 As recOrderBy,'' AS LinkOpen " & _
                    " From GenMst Where GenID = '045' And recEnable = 1 " & _
                    " " & IIf(blnUserConfig Or LoadAll, "", " And LocID = 'SYS' ") & " "

                strView &= " UNION SELECT '" & strReportID & "' As RepID, " & _
                    " '011~'+pGenRowID+'~11' As ColumnNo, MainDescr +' - ' +(Case When numVal3=2 Then 'Submission ' Else 'Start ' End) +'Actual Date' As ColumnName, " & _
                    " 0 As IsDefault, " & _
                    " 'StartAct_'+pGenRowID As FieldName, 'D' FieldType, 0 As FieldPrecision, 0 As FieldFormula, 12 As FieldWidth, 0 As FieldWrap, " & _
                    " 0 As TotalFormula, '' As FormulaField, '" & IIf(strReportID = "MIS217ITEM", "89~30~00", "") & "' As FormulaTypeDs, '' As TableColumn, '' As TableJoin, 0 As ShowCommercialInfo, 0 As recOrderBy,'' AS LinkOpen " & _
                    " From GenMst Where GenID = '045' And recEnable = 1 And numVal3 in(2,3) "

                strView &= " UNION SELECT '" & strReportID & "' As RepID, " & _
                    " '011~'+pGenRowID+'~12' As ColumnNo, MainDescr +' - ' +(Case When numVal3=2 Then 'Approval ' When numVal3=3 Then 'Completion ' Else '' End) +'Actual Date' As ColumnName, " & _
                    " (Case LocID When 'SYS' Then 1 Else 0 End) As IsDefault, " & _
                    " 'ACT_'+pGenRowID As FieldName, 'D' FieldType, 0 As FieldPrecision, 0 As FieldFormula, 12 As FieldWidth, 0 As FieldWrap, " & _
                    " 0 As TotalFormula, '' As FormulaField, '" & IIf(strReportID = "MIS217ITEM", "89~30~00", "") & "' As FormulaTypeDs, '' As TableColumn, '' As TableJoin, 0 As ShowCommercialInfo, 0 As recOrderBy,'' AS LinkOpen " & _
                    " From GenMst Where GenID = '045' And recEnable = 1 " & _
                    " " & IIf(blnUserConfig Or LoadAll, "", " And LocID = 'SYS' ") & " "

                strView &= " UNION SELECT '" & strReportID & "' As RepID, " & _
                    " '011~'+pGenRowID+'~16' As ColumnNo, MainDescr +' - Produced-T-D' As ColumnName, " & _
                    " 0 As IsDefault, " & _
                    " 'ProdQty_'+pGenRowID As FieldName, 'N' FieldType, 0 As FieldPrecision, 1 As FieldFormula, 0 As FieldWidth, 0 As FieldWrap, " & _
                    " 0 As TotalFormula, '' As FormulaField, '" & IIf(strReportID = "MIS217ITEM", "89~10~00", "") & "' As FormulaTypeDs, '' As TableColumn, '' As TableJoin, 0 As ShowCommercialInfo, 0 As recOrderBy,'' AS LinkOpen " & _
                    " From GenMst Where GenID = '045' And recEnable = 1 And numVal3 = 3 "

                strView &= " UNION SELECT '" & strReportID & "' As RepID, " & _
                    " '011~'+pGenRowID+'~13' As ColumnNo, MainDescr +' - Remarks' As ColumnName, " & _
                    " (Case LocID When 'SYS' Then 1 Else 0 End) As IsDefault, " & _
                    " 'Remarks_'+pGenRowID As FieldName, 'C' FieldType, 0 As FieldPrecision, 0 As FieldFormula, 0 As FieldWidth, 1 As FieldWrap, " & _
                    " 0 As TotalFormula, '' As FormulaField,  '" & IIf(strReportID = "MIS217ITEM", "89~20~00", "") & "' As FormulaTypeDs, '' As TableColumn, '' As TableJoin, 0 As ShowCommercialInfo, 0 As recOrderBy,'' AS LinkOpen " & _
                    " From GenMst Where GenID = '045' And recEnable = 1 " & _
                    " " & IIf(blnUserConfig Or LoadAll, "", " And LocID = 'SYS' ") & " "

                strView &= " UNION SELECT '" & strReportID & "' As RepID, " & _
                   " '011~'+pGenRowID+'~25' As ColumnNo, MainDescr +' - AddOn' As ColumnName, " & _
                   " (Case LocID When 'SYS' Then 1 Else 0 End) As IsDefault, " & _
                   " 'AddOn_'+pGenRowID As FieldName, 'C' FieldType, 0 As FieldPrecision, 0 As FieldFormula, 0 As FieldWidth, 1 As FieldWrap, " & _
                   " 0 As TotalFormula, '' As FormulaField,  '" & IIf(strReportID = "MIS217ITEM", "89~20~00", "") & "' As FormulaTypeDs, '' As TableColumn, '' As TableJoin, 0 As ShowCommercialInfo, 0 As recOrderBy,'' AS LinkOpen " & _
                   " From GenMst Where GenID = '045' And recEnable = 1 " & _
                   " " & IIf(blnUserConfig Or LoadAll, "", " And LocID = 'SYS' ") & " "

                strView &= " UNION SELECT '" & strReportID & "' As RepID, " & _
                        " '011~'+pGenRowID+'~04' As ColumnNo, MainDescr +' - Plan Date' As ColumnName, " & _
                        " (Case LocID When 'SYS' Then 1 Else 0 End) As IsDefault, " & _
                        " 'PLN_'+pGenRowID As FieldName, 'D' FieldType, 0 As FieldPrecision, 0 As FieldFormula, 12 As FieldWidth, 0 As FieldWrap, " & _
                        " 0 As TotalFormula, '' As FormulaField,  '" & IIf(strReportID = "MIS217ITEM", "89~30~00", "") & "' As FormulaTypeDs, '' As TableColumn, '' As TableJoin, 0 As ShowCommercialInfo, 0 As recOrderBy,'' AS LinkOpen " & _
                        " From GenMst Where GenID = '045' And recEnable = 1 " & _
                        " " & IIf(blnUserConfig Or LoadAll, "", " And LocID = 'SYS' ") & " "

                strView &= " UNION SELECT '" & strReportID & "' As RepID, " & _
                    " '011~'+pGenRowID+'~05' As ColumnNo, MainDescr +' - Inspector' As ColumnName, " & _
                    " (Case LocID When 'SYS' Then 1 Else 0 End) As IsDefault, " & _
                    " 'STM_'+pGenRowID As FieldName, 'C' FieldType, 0 As FieldPrecision, 0 As FieldFormula, 0 As FieldWidth, 0 As FieldWrap, " & _
                    " 0 As TotalFormula, '' As FormulaField,  '" & IIf(strReportID = "MIS217ITEM", "89~20~00", "") & "' As FormulaTypeDs, '' As TableColumn, '' As TableJoin, 0 As ShowCommercialInfo, 0 As recOrderBy,'' AS LinkOpen " & _
                    " From GenMst Where GenID = '045' And recEnable = 1 AND ((LocID = 'SYS') OR (pGenRowID in (SELECT GenRowID FROM GenSizeGroupMst)))" & _
                    " " & IIf(blnUserConfig Or LoadAll, "", " And LocID = 'SYS' ") & " "

                strView &= " UNION SELECT '" & strReportID & "' As RepID, " & _
                    " '011~'+pGenRowID+'~45' As ColumnNo, MainDescr +' - Inspection Date' As ColumnName, " & _
                    " 0 As IsDefault, " & _
                    " 'INSPDT_'+pGenRowID As FieldName, 'D' FieldType, 0 As FieldPrecision, 0 As FieldFormula, 12 As FieldWidth, 0 As FieldWrap, " & _
                    " 0 As TotalFormula, '' As FormulaField,  '" & IIf(strReportID = "MIS217ITEM", "89~30~00", "") & "' As FormulaTypeDs, '' As TableColumn, '' As TableJoin, 0 As ShowCommercialInfo, 0 As recOrderBy,'' AS LinkOpen " & _
                    " From GenMst Where GenID = '045' And recEnable = 1 AND LocID = 'SYS'" & _
                    " " & IIf(blnUserConfig Or LoadAll, "", " And LocID = 'SYS' ") & " "

                strView &= " UNION SELECT '" & strReportID & "' As RepID, " & _
                    " '011~'+pGenRowID+'~46' As ColumnNo, MainDescr +' - Inspection Status' As ColumnName, " & _
                    " 0 As IsDefault, " & _
                    " 'INSPSTAT_'+pGenRowID As FieldName, 'C' FieldType, 0 As FieldPrecision, 0 As FieldFormula, 0 As FieldWidth, 0 As FieldWrap, " & _
                    " 0 As TotalFormula, '' As FormulaField,  '" & IIf(strReportID = "MIS217ITEM", "89~20~00", "") & "' As FormulaTypeDs, '' As TableColumn, '' As TableJoin, 0 As ShowCommercialInfo, 0 As recOrderBy,'' AS LinkOpen " & _
                    " From GenMst Where GenID = '045' And recEnable = 1 AND LocID = 'SYS'" & _
                    " " & IIf(blnUserConfig Or LoadAll, "", " And LocID = 'SYS' ") & " "

                strView &= " UNION SELECT '" & strReportID & "' As RepID, " & _
                    " '011~'+pGenRowID+'~06' As ColumnNo, MainDescr +' - ' +(Case When numVal3=2 Then 'Approval ' When numVal3=3 Then 'Completion ' Else '' End) +'Delayed Days' As ColumnName, " & _
                    " (Case LocID When 'SYS' Then 1 Else 0 End) As IsDefault, " & _
                    " 'DAY_'+pGenRowID As FieldName, 'N' FieldType, 0 As FieldPrecision, 0 As FieldFormula, 0 As FieldWidth, 0 As FieldWrap, " & _
                    " 0 As TotalFormula, '' As FormulaField,  '" & IIf(strReportID = "MIS217ITEM", "89~30~00", "") & "' As FormulaTypeDs, '' As TableColumn, '' As TableJoin, 0 As ShowCommercialInfo, 0 As recOrderBy,'' AS LinkOpen " & _
                    " From GenMst Where GenID = '045' And recEnable = 1 " & _
                    " " & IIf(blnUserConfig Or LoadAll, "", " And LocID = 'SYS' ") & " "

                strView &= " UNION SELECT '" & strReportID & "' As RepID, " & _
                    " '011~'+pGenRowID+'~07' As ColumnNo, MainDescr+' - ' +(Case When numVal3=2 Then 'Submission ' Else 'Start ' END) +'Delayed Days' As ColumnName, " & _
                    " (Case LocID When 'SYS' Then 1 Else 0 End) As IsDefault, " & _
                    " 'DAYS_'+pGenRowID As FieldName, 'N' FieldType, 0 As FieldPrecision, 0 As FieldFormula, 0 As FieldWidth, 0 As FieldWrap, " & _
                    " 0 As TotalFormula, '' As FormulaField,  '" & IIf(strReportID = "MIS217ITEM", "89~30~00", "") & "' As FormulaTypeDs, '' As TableColumn, '' As TableJoin, 0 As ShowCommercialInfo, 0 As recOrderBy,'' AS LinkOpen " & _
                    " From GenMst Where GenID = '045' And recEnable = 1 And numVal3 in(2,3) " & _
                    " " & IIf(blnUserConfig Or LoadAll, "", " And LocID = 'SYS' ") & " "

                strView &= " UNION SELECT '" & strReportID & "' As RepID, " & _
                    " '011~'+pGenRowID+'~08' As ColumnNo, MainDescr +' - Status' As ColumnName, " & _
                    " (Case LocID When 'SYS' Then 1 Else 0 End) As IsDefault, " & _
                    " 'STT_'+pGenRowID As FieldName, 'C' FieldType, 0 As FieldPrecision, 0 As FieldFormula, 0 As FieldWidth, 0 As FieldWrap, " & _
                    " 0 As TotalFormula, '' As FormulaField,  '" & IIf(strReportID = "MIS217ITEM", "89~30~00", "") & "' As FormulaTypeDs, '' As TableColumn, '' As TableJoin, 0 As ShowCommercialInfo, 0 As recOrderBy,'' AS LinkOpen " & _
                    " From GenMst Where GenID = '045' And recEnable = 1 " & _
                    " " & IIf(blnUserConfig Or LoadAll, "", " And LocID = 'SYS' ") & " "

                strView &= " UNION SELECT '" & strReportID & "' As RepID, " & _
                    " '011~'+pGenRowID+'~18' As ColumnNo, MainDescr +' - Rescheduled Count' As ColumnName, " & _
                    " (Case LocID When 'SYS' Then 1 Else 0 End) As IsDefault, " & _
                    " 'TRC_'+pGenRowID As FieldName, 'N' FieldType, 0 As FieldPrecision, 0 As FieldFormula, 0 As FieldWidth, 1 As FieldWrap, " & _
                    " 0 As TotalFormula, '' As FormulaField,  '" & IIf(strReportID = "MIS217ITEM", "89~10~00", "") & "' As FormulaTypeDs, '' As TableColumn, '' As TableJoin, 0 As ShowCommercialInfo, 0 As recOrderBy,'' AS LinkOpen " & _
                    " From GenMst Where GenID = '045' And recEnable = 1 " & _
                    " " & IIf(blnUserConfig Or LoadAll, "", " And LocID = 'SYS' ") & " "

                strView &= " UNION SELECT '" & strReportID & "' As RepID, " & _
                    " '011~'+pGenRowID+'~19' As ColumnNo, MainDescr +' - Rejection Count' As ColumnName, " & _
                    " (Case LocID When 'SYS' Then 1 Else 0 End) As IsDefault, " & _
                    " 'AFC_'+pGenRowID As FieldName, 'N' FieldType, 0 As FieldPrecision, 0 As FieldFormula, 0 As FieldWidth, 1 As FieldWrap, " & _
                    " 0 As TotalFormula, '' As FormulaField,  '" & IIf(strReportID = "MIS217ITEM", "89~10~00", "") & "' As FormulaTypeDs, '' As TableColumn, '' As TableJoin, 0 As ShowCommercialInfo, 0 As recOrderBy,'' AS LinkOpen " & _
                    " From GenMst Where GenID = '045' And recEnable = 1 And (numVal3 = 2 Or LocID = 'SYS') " & _
                    " " & IIf(blnUserConfig Or LoadAll, "", " And LocID = 'SYS' ") & " "

                strView &= " UNION SELECT '" & strReportID & "' As RepID, " & _
                    " '011~'+pGenRowID+'~38' As ColumnNo, MainDescr +' - Rescheduled Log' As ColumnName, " & _
                    " (Case LocID When 'SYS' Then 1 Else 0 End) As IsDefault, " & _
                    " 'TRL_'+pGenRowID As FieldName, 'C' FieldType, 0 As FieldPrecision, 0 As FieldFormula, 0 As FieldWidth, 0 As FieldWrap, " & _
                    " 0 As TotalFormula, '' As FormulaField,  '" & IIf(strReportID = "MIS217ITEM", "89~20~00", "") & "' As FormulaTypeDs, '' As TableColumn, '' As TableJoin, 0 As ShowCommercialInfo, 0 As recOrderBy,'' AS LinkOpen " & _
                    " From GenMst Where GenID = '045' And recEnable = 1 " & _
                    " " & IIf(blnUserConfig Or LoadAll, "", " And LocID = 'SYS' ") & " "

                strView &= " UNION SELECT '" & strReportID & "' As RepID, " & _
                    " '011~'+pGenRowID+'~39' As ColumnNo, MainDescr +' - Rejection Log' As ColumnName, " & _
                    " (Case LocID When 'SYS' Then 1 Else 0 End) As IsDefault, " & _
                    " 'AFL_'+pGenRowID As FieldName, 'C' FieldType, 0 As FieldPrecision, 0 As FieldFormula, 0 As FieldWidth, 0 As FieldWrap, " & _
                    " 0 As TotalFormula, '' As FormulaField,  '" & IIf(strReportID = "MIS217ITEM", "89~20~00", "") & "' As FormulaTypeDs, '' As TableColumn, '' As TableJoin, 0 As ShowCommercialInfo, 0 As recOrderBy,'' AS LinkOpen " & _
                    " From GenMst Where GenID = '045' And recEnable = 1 And (numVal3 = 2 Or LocID = 'SYS') " & _
                    " " & IIf(blnUserConfig Or LoadAll, "", " And LocID = 'SYS' ") & " "

                strView &= " UNION SELECT '" & strReportID & "' As RepID, " & _
                    " '011~'+pGenRowID+'~99' As ColumnNo, MainDescr +' - Applicability' As ColumnName, " & _
                    " 0 As IsDefault, " & _
                    " '_h_Applicability_'+pGenRowID As FieldName, 'C' FieldType, 0 As FieldPrecision, 0 As FieldFormula, 0 As FieldWidth, 0 As FieldWrap, " & _
                    " 0 As TotalFormula, '' As FormulaField,  '" & IIf(strReportID = "MIS217ITEM", "89~00~01", "") & "' As FormulaTypeDs, '' As TableColumn, '' As TableJoin, 0 As ShowCommercialInfo, 0 As recOrderBy,'' AS LinkOpen " & _
                    " From GenMst Where GenID = '045' And recEnable = 1 " & _
                    " " & IIf(blnUserConfig Or LoadAll, "", " And LocID = 'SYS' ") & " "

                strView &= " ) "

            ElseIf strReportID = "217QA" Then               ' PO QA MIS
                strView = "(Select RepID, ColumnNo, ColumnName, " & _
                    " IsDefault, FieldName, FieldType, FieldPrecision, FieldFormula, FieldWidth, FieldWrap, " & _
                     " " & IIf(CommonFxn.GetValidationValue(53) > 0, "TotalFormula", "0 ") & " As TotalFormula, " & _
                    " " & IIf(CommonFxn.GetValidationValue(53) > 0, "FormulaField", " '' ") & " as FormulaField, " & _
                    " ISNULL(FormulaTypeDs,'') As FormulaTypeDs, ISNULL(TableColumn,'') As TableColumn, ISNULL(TableJoin,'') As TableJoin, ShowCommercialInfo, recOrderBy,IsNull(LinkOpen,'') As LinkOpen " & _
                    " From sysRepConfig Where RepID = '" & strReportID & "' " & _
                    "                Union                              " & _
                    " Select '" & strReportID & "' As RepID, '011~'+pGenRowID+'~1' As ColumnNo, MainDescr +' - Target Date' As ColumnName, " & _
                    " (Case LocID When 'SYS' Then 1 Else 0 End) As IsDefault, " & _
                    " 'TGT_'+pGenRowID As FieldName, 'D' FieldType, 0 As FieldPrecision, 0 As FieldFormula, 12 As FieldWidth, 0 As FieldWrap, " & _
                    " 0 As TotalFormula, '' As FormulaField, '' As FormulaTypeDs, '' As TableColumn, '' As TableJoin, 0 As ShowCommercialInfo, 0 As recOrderBy,'' AS LinkOpen " & _
                    " From GenMst Where GenID = '045' And recEnable = 1 " & _
                    " " & IIf(blnUserConfig Or LoadAll, "", " And LocID = 'SYS' ") & " " & _
                    "                Union                              " & _
                    " Select '" & strReportID & "' As RepID, '011~'+pGenRowID+'~2' As ColumnNo, MainDescr +' - Completion Date' As ColumnName, " & _
                    " (Case LocID When 'SYS' Then 1 Else 0 End) As IsDefault, " & _
                    " 'ACT_'+pGenRowID As FieldName, 'D' FieldType, 0 As FieldPrecision, 0 As FieldFormula, 12 As FieldWidth, 0 As FieldWrap, " & _
                    " 0 As TotalFormula, '' As FormulaField, '' As FormulaTypeDs, '' As TableColumn, '' As TableJoin, 0 As ShowCommercialInfo, 0 As recOrderBy,'' AS LinkOpen " & _
                    " From GenMst Where GenID = '045' And recEnable = 1 " & _
                    " " & IIf(blnUserConfig Or LoadAll, "", " And LocID = 'SYS' ") & " " & _
                    "                Union                              " & _
                    " Select '" & strReportID & "' As RepID, '011~'+pGenRowID+'~6' As ColumnNo, MainDescr +' - Days' As ColumnName, " & _
                    " (Case LocID When 'SYS' Then 1 Else 0 End) As IsDefault, " & _
                    " 'DAY_'+pGenRowID As FieldName, 'N' FieldType, 0 As FieldPrecision, 0 As FieldFormula, 0 As FieldWidth, 0 As FieldWrap, " & _
                    " 0 As TotalFormula, '' As FormulaField, '' As FormulaTypeDs, '' As TableColumn, '' As TableJoin, 0 As ShowCommercialInfo, 0 As recOrderBy,'' AS LinkOpen " & _
                    " From GenMst Where GenID = '045' And recEnable = 1 " & _
                    " " & IIf(blnUserConfig Or LoadAll, "", " And LocID = 'SYS' ") & " " & _
                    "                Union                              " & _
                    " Select '" & strReportID & "' As RepID, '011~'+pGenRowID+'~7' As ColumnNo, MainDescr +' - Completion & Timeliness' As ColumnName, " & _
                    " (Case LocID When 'SYS' Then 1 Else 0 End) As IsDefault, " & _
                    " 'STT_'+pGenRowID As FieldName, 'C' FieldType, 0 As FieldPrecision, 0 As FieldFormula, 12 As FieldWidth, 1 As FieldWrap, " & _
                    " 0 As TotalFormula, '' As FormulaField, '' As FormulaTypeDs, '' As TableColumn, '' As TableJoin, 0 As ShowCommercialInfo, 0 As recOrderBy,'' AS LinkOpen " & _
                    " From GenMst Where GenID = '045' And recEnable = 1 " & _
                    " " & IIf(blnUserConfig Or LoadAll, "", " And LocID = 'SYS' ") & " " & _
                    " ) "
            ElseIf strReportID = "221" Then               ' Order Tracking For CAZ
                strView = "(Select RepID, ColumnNo, ColumnName, " & _
                    " IsDefault, FieldName, FieldType, FieldPrecision, FieldFormula, FieldWidth, FieldWrap, " & _
                    " " & IIf(CommonFxn.GetValidationValue(53) > 0, "TotalFormula", "0 ") & " As TotalFormula, " & _
                    " " & IIf(CommonFxn.GetValidationValue(53) > 0, "FormulaField", " '' ") & " as FormulaField, " & _
                    " ISNULL(FormulaTypeDs,'') As FormulaTypeDs, ISNULL(TableColumn,'') As TableColumn, ISNULL(TableJoin,'') As TableJoin, ShowCommercialInfo, recOrderBy,'' AS LinkOpen " & _
                    " From sysRepConfig Where RepID = '" & strReportID & "' " & _
                    "                Union                              " & _
                    " Select '" & strReportID & "' As RepID, '011~'+pGenRowID+'~01' As ColumnNo, MainDescr +' - ' +(Case When numVal3=2 Then 'Submission ' Else 'Start ' End) +' Target Date' As ColumnName, " & _
                    " 0 As IsDefault, " & _
                    " 'StartTGT_'+pGenRowID As FieldName, 'D' FieldType, 0 As FieldPrecision, 0 As FieldFormula, 12 As FieldWidth, 0 As FieldWrap, " & _
                    " 0 As TotalFormula, '' As FormulaField, '' As FormulaTypeDs, '' As TableColumn, '' As TableJoin, 0 As ShowCommercialInfo, 0 As recOrderBy,'' AS LinkOpen " & _
                    " From GenMst Where GenID = '045' And recEnable = 1 And numVal3 in(2,3) " & _
                    "                Union                              " & _
                    " Select '" & strReportID & "' As RepID, '011~'+pGenRowID+'~02' As ColumnNo, MainDescr +' - ' +(Case When numVal3=2 Then 'Approval ' When numVal3=3 Then 'Completion ' Else '' End) +' Target Date' As ColumnName, " & _
                    " (Case LocID When 'SYS' Then 1 Else 0 End) As IsDefault, " & _
                    " 'TGT_'+pGenRowID As FieldName, 'D' FieldType, 0 As FieldPrecision, 0 As FieldFormula, 12 As FieldWidth, 0 As FieldWrap, " & _
                    " 0 As TotalFormula, '' As FormulaField, '' As FormulaTypeDs, '' As TableColumn, '' As TableJoin, 0 As ShowCommercialInfo, 0 As recOrderBy,'' AS LinkOpen " & _
                    " From GenMst Where GenID = '045' And recEnable = 1 " & _
                    " " & IIf(blnUserConfig Or LoadAll, "", " And LocID = 'SYS' ") & " " & _
                    "                Union                              " & _
                    " Select '" & strReportID & "' As RepID, '011~'+pGenRowID+'~11' As ColumnNo, MainDescr +' - ' +(Case When numVal3=2 Then 'Submission ' Else 'Start ' End) +' Actual Date' As ColumnName, " & _
                    " 0 As IsDefault, " & _
                    " 'StartAct_'+pGenRowID As FieldName, 'D' FieldType, 0 As FieldPrecision, 0 As FieldFormula, 12 As FieldWidth, 0 As FieldWrap, " & _
                    " 0 As TotalFormula, '' As FormulaField, '' As FormulaTypeDs, '' As TableColumn, '' As TableJoin, 0 As ShowCommercialInfo, 0 As recOrderBy,'' AS LinkOpen " & _
                    " From GenMst Where GenID = '045' And recEnable = 1 And numVal3 in(2,3)" & _
                    "                Union                              " & _
                    " Select '" & strReportID & "' As RepID, '011~'+pGenRowID+'~12' As ColumnNo, MainDescr +' - ' +(Case When numVal3=2 Then 'Approval ' When numVal3=3 Then 'Completion ' Else '' End) +' Actual Date' As ColumnName, " & _
                    " (Case LocID When 'SYS' Then 1 Else 0 End) As IsDefault, " & _
                    " 'ACT_'+pGenRowID As FieldName, 'D' FieldType, 0 As FieldPrecision, 0 As FieldFormula, 12 As FieldWidth, 0 As FieldWrap, " & _
                    " 0 As TotalFormula, '' As FormulaField, '' As FormulaTypeDs, '' As TableColumn, '' As TableJoin, 0 As ShowCommercialInfo, 0 As recOrderBy,'' AS LinkOpen " & _
                    " From GenMst Where GenID = '045' And recEnable = 1 " & _
                    " " & IIf(blnUserConfig Or LoadAll, "", " And LocID = 'SYS' ") & " " & _
                    "                Union                              " & _
                    " Select '" & strReportID & "' As RepID, '011~'+pGenRowID+'~13' As ColumnNo, MainDescr +' - Remarks' As ColumnName, " & _
                    " (Case LocID When 'SYS' Then 1 Else 0 End) As IsDefault, " & _
                    " 'Remarks_'+pGenRowID As FieldName, 'C' FieldType, 0 As FieldPrecision, 0 As FieldFormula, 0 As FieldWidth, 1 As FieldWrap, " & _
                    " 0 As TotalFormula, '' As FormulaField, '' As FormulaTypeDs, '' As TableColumn, '' As TableJoin, 0 As ShowCommercialInfo, 0 As recOrderBy,'' AS LinkOpen " & _
                    " From GenMst Where GenID = '045' And recEnable = 1 " & _
                    " " & IIf(blnUserConfig Or LoadAll, "", " And LocID = 'SYS' ") & " " & _
                    " ) "
            ElseIf strReportID = "317" Then               ' PO History
                strView = "(Select RepID, ColumnNo, ColumnName, " & _
                    " IsDefault, FieldName, FieldType, FieldPrecision, FieldFormula, FieldWidth, FieldWrap, " & _
                    " " & IIf(CommonFxn.GetValidationValue(53) > 0, "TotalFormula", "0 ") & " As TotalFormula," & _
                    " " & IIf(CommonFxn.GetValidationValue(53) > 0, "FormulaField", " '' ") & " as FormulaField, " & _
                    " ISNULL(FormulaTypeDs,'') As FormulaTypeDs, ISNULL(TableColumn,'') As TableColumn, ISNULL(TableJoin,'') As TableJoin, ShowCommercialInfo, recOrderBy,'' AS LinkOpen " & _
                    " From sysRepConfig Where RepID = '" & strReportID & "' " & _
                    "                Union                              " & _
                    " Select '" & strReportID & "' As RepID, '011~'+pGenRowID+'~1' As ColumnNo, MainDescr +' - Target Date' As ColumnName, " & _
                    " (Case LocID When 'SYS' Then 1 Else 0 End) As IsDefault, " & _
                    " 'TGT_'+pGenRowID As FieldName, 'D' FieldType, 0 As FieldPrecision, 0 As FieldFormula, 12 As FieldWidth, 0 As FieldWrap, " & _
                    " 0 As TotalFormula, '' As FormulaField, '' As FormulaTypeDs, '' As TableColumn, '' As TableJoin, 0 As ShowCommercialInfo, 0 As recOrderBy,'' AS LinkOpen " & _
                    " From GenMst Where GenID = '045' And recEnable = 1 " & _
                    " " & IIf(blnUserConfig Or LoadAll, "", " And LocID = 'SYS' ") & " " & _
                    "                Union                              " & _
                    " Select '" & strReportID & "' As RepID, '011~'+pGenRowID+'~2' As ColumnNo, MainDescr +' - Completion Date' As ColumnName, " & _
                    " (Case LocID When 'SYS' Then 1 Else 0 End) As IsDefault, " & _
                    " 'ACT_'+pGenRowID As FieldName, 'D' FieldType, 0 As FieldPrecision, 0 As FieldFormula, 12 As FieldWidth, 0 As FieldWrap, " & _
                    " 0 As TotalFormula, '' As FormulaField, '' As FormulaTypeDs, '' As TableColumn, '' As TableJoin, 0 As ShowCommercialInfo, 0 As recOrderBy,'' AS LinkOpen " & _
                    " From GenMst Where GenID = '045' And recEnable = 1 " & _
                    " " & IIf(blnUserConfig Or LoadAll, "", " And LocID = 'SYS' ") & " " & _
                    "                Union                              " & _
                    " Select '" & strReportID & "' As RepID, '011~'+pGenRowID+'~3' As ColumnNo, MainDescr +' - Inspector Name' As ColumnName, " & _
                    " 1 As IsDefault, " & _
                    " 'Inspector_'+pGenRowID As FieldName, 'C' FieldType, 0 As FieldPrecision, 0 As FieldFormula, 0 As FieldWidth, 1 As FieldWrap, " & _
                    " 0 As TotalFormula, '' As FormulaField, '' As FormulaTypeDs, '' As TableColumn, '' As TableJoin, 0 As ShowCommercialInfo, 0 As recOrderBy,'' AS LinkOpen " & _
                    " From GenMst Where GenID = '045' And recEnable = 1 And LocID = 'SYS' " & _
                    "                Union                              " & _
                    " Select '" & strReportID & "' As RepID, '011~'+pGenRowID+'~4' As ColumnNo, MainDescr +' - Accepted Quantity' As ColumnName, " & _
                    " 0 As IsDefault, " & _
                    " 'AcceptedQuantity_'+pGenRowID As FieldName, 'N' FieldType, 0 As FieldPrecision, 0 As FieldFormula, 0 As FieldWidth, 1 As FieldWrap, " & _
                    " 0 As TotalFormula, '' As FormulaField, '' As FormulaTypeDs, '' As TableColumn, '' As TableJoin, 0 As ShowCommercialInfo, 0 As recOrderBy,'' AS LinkOpen " & _
                    " From GenMst Where GenID = '045' And recEnable = 1 And LocID = 'SYS' " & _
                    "                Union                              " & _
                    " Select '" & strReportID & "' As RepID, '011~'+pGenRowID+'~5' As ColumnNo, MainDescr +' - Expiry Date' As ColumnName, " & _
                    " 0 As IsDefault, " & _
                    " 'ExpiryDate_'+pGenRowID As FieldName, 'D' FieldType, 0 As FieldPrecision, 0 As FieldFormula, 12 As FieldWidth, 1 As FieldWrap, " & _
                    " 0 As TotalFormula, '' As FormulaField, '' As FormulaTypeDs, '' As TableColumn, '' As TableJoin, 0 As ShowCommercialInfo, 0 As recOrderBy,'' AS LinkOpen " & _
                    " From GenMst Where GenID = '045' And recEnable = 1 And numVal3 > 0 " & _
                    "                Union                              " & _
                    " Select '" & strReportID & "' As RepID, '011~'+pGenRowID+'~6' As ColumnNo, MainDescr +' - Remarks' As ColumnName, " & _
                    " (Case LocID When 'SYS' Then 1 Else 0 End) As IsDefault, " & _
                    " 'Remarks_'+pGenRowID As FieldName, 'C' FieldType, 0 As FieldPrecision, 0 As FieldFormula, 0 As FieldWidth, 1 As FieldWrap, " & _
                    " 0 As TotalFormula, '' As FormulaField, '' As FormulaTypeDs, '' As TableColumn, '' As TableJoin, 0 As ShowCommercialInfo, 0 As recOrderBy,'' AS LinkOpen " & _
                    " From GenMst Where GenID = '045' And recEnable = 1 " & _
                    " " & IIf(blnUserConfig Or LoadAll, "", " And LocID = 'SYS' ") & " " & _
                    " ) "
            ElseIf strReportID = "343" OrElse strReportID = "344" Then               ' Production(343) & Procurement(344) Status
                strView = "( "
                strView &= " SELECT RepID, ColumnNo, ColumnName, " & _
                    " IsDefault, FieldName, FieldType, FieldPrecision, FieldFormula, FieldWidth, FieldWrap, " & _
                    " " & IIf(CommonFxn.GetValidationValue(53) > 0, "TotalFormula", "0 ") & " As TotalFormula," & _
                    " " & IIf(CommonFxn.GetValidationValue(53) > 0, "FormulaField", " '' ") & " As FormulaField, " & _
                    " ISNULL(FormulaTypeDs,'') As FormulaTypeDs, " & _
                    " ISNULL(TableColumn,'') As TableColumn, ISNULL(TableJoin,'') As TableJoin, ShowCommercialInfo, recOrderBy,IsNull(LinkOpen,'') As LinkOpen " & _
                    " FROM sysRepConfig WHERE RepID = '" & strReportID & "' "
                strView &= " )"

            ElseIf strReportID = "MIS016" Then            ' Sample Quotation
                strView = "(SELECT RepID, ColumnNo, ColumnName, " & _
                    " IsDefault, FieldName, FieldType, FieldPrecision, FieldFormula, FieldWidth, FieldWrap, " & _
                    " " & IIf(CommonFxn.GetValidationValue(53) > 0, "TotalFormula", "0 ") & " As TotalFormula, " & _
                    " " & IIf(CommonFxn.GetValidationValue(53) > 0, "FormulaField", " '' ") & " as FormulaField, " & _
                    " ISNULL(FormulaTypeDs,'') As FormulaTypeDs, ISNULL(TableColumn,'') As TableColumn, ISNULL(TableJoin,'') As TableJoin, ShowCommercialInfo, recOrderBy,IsNull(LinkOpen,'') As LinkOpen " & _
                    " From sysRepConfig Where RepID = '" & strReportID & "' "

                strView &= " UNION SELECT '" & strReportID & "' As RepID, " & _
                    " '011~'+pGenRowID+'~01' As ColumnNo, MainDescr +' - ' +(Case When numVal3=2 Then 'Submission ' Else 'Start ' End) +' Target Date' As ColumnName, " & _
                    " 0 As IsDefault, " & _
                    " 'StartTGT_'+pGenRowID As FieldName, 'D' FieldType, 0 As FieldPrecision, 0 As FieldFormula, 12 As FieldWidth, 0 As FieldWrap, " & _
                    " 0 As TotalFormula, '' As FormulaField, '' As FormulaTypeDs, '' As TableColumn, '' As TableJoin, 0 As ShowCommercialInfo, 0 As recOrderBy,'' AS LinkOpen " & _
                    " From GenMst Where GenID = '047' And recEnable = 1 And numVal3 in(2,3) "

                strView &= " UNION SELECT '" & strReportID & "' As RepID, " & _
                    " '011~'+pGenRowID+'~02' As ColumnNo, MainDescr +' - ' +(Case When numVal3=2 Then 'Approval ' When numVal3=3 Then 'Completion ' Else '' End) +' Target Date' As ColumnName, " & _
                    " (Case LocID When 'SYS' Then 1 Else 0 End) As IsDefault, " & _
                    " 'TGT_'+pGenRowID As FieldName, 'D' FieldType, 0 As FieldPrecision, 0 As FieldFormula, 12 As FieldWidth, 0 As FieldWrap, " & _
                    " 0 As TotalFormula, '' As FormulaField, '' As FormulaTypeDs, '' As TableColumn, '' As TableJoin, 0 As ShowCommercialInfo, 0 As recOrderBy,'' AS LinkOpen " & _
                    " From GenMst Where GenID = '047' And recEnable = 1 " & _
                    " " & IIf(blnUserConfig Or LoadAll, "", " And LocID = 'SYS' ") & " "

                strView &= " UNION SELECT '" & strReportID & "' As RepID, " & _
                    "  '011~'+pGenRowID+'~11' As ColumnNo, MainDescr +' - ' +(Case When numVal3=2 Then 'Submission ' Else 'Start ' End) +' Actual Date' As ColumnName, " & _
                    " 0 As IsDefault, " & _
                    " 'StartAct_'+pGenRowID As FieldName, 'D' FieldType, 0 As FieldPrecision, 0 As FieldFormula, 12 As FieldWidth, 0 As FieldWrap, " & _
                    " 0 As TotalFormula, '' As FormulaField, '' As FormulaTypeDs, '' As TableColumn, '' As TableJoin, 0 As ShowCommercialInfo, 0 As recOrderBy,'' AS LinkOpen " & _
                    " From GenMst Where GenID = '047' And recEnable = 1 And numVal3 in(2,3) "

                strView &= " UNION SELECT '" & strReportID & "' As RepID, " & _
                    " '011~'+pGenRowID+'~12' As ColumnNo, MainDescr +' - ' +(Case When numVal3=2 Then 'Approval ' When numVal3=3 Then 'Completion ' Else '' End) +' Actual Date' As ColumnName, " & _
                    " (Case LocID When 'SYS' Then 1 Else 0 End) As IsDefault, " & _
                    " 'ACT_'+pGenRowID As FieldName, 'D' FieldType, 0 As FieldPrecision, 0 As FieldFormula, 12 As FieldWidth, 1 As FieldWrap, " & _
                    " 0 As TotalFormula, '' As FormulaField, '' As FormulaTypeDs, '' As TableColumn, '' As TableJoin, 0 As ShowCommercialInfo, 0 As recOrderBy,'' AS LinkOpen " & _
                    " From GenMst Where GenID = '047' And recEnable = 1 " & _
                    " " & IIf(blnUserConfig Or LoadAll, "", " And LocID = 'SYS' ") & " "

                strView &= " ) "

            ElseIf strReportID = "016" Then            ' Sample Tracking
                strView = "(Select RepID, ColumnNo, ColumnName, " & _
                    " IsDefault, FieldName, FieldType, FieldPrecision, FieldFormula, FieldWidth, FieldWrap, " & _
                    " " & IIf(CommonFxn.GetValidationValue(53) > 0, "TotalFormula", "0 ") & " As TotalFormula," & _
                    " " & IIf(CommonFxn.GetValidationValue(53) > 0, "FormulaField", " '' ") & " as FormulaField, " & _
                    " ISNULL(FormulaTypeDs,'') As FormulaTypeDs,  ISNULL(TableColumn,'') As TableColumn, ISNULL(TableJoin,'') As TableJoin, ShowCommercialInfo, recOrderBy,IsNull(LinkOpen,'') As LinkOpen " & _
                    " From sysRepConfig Where RepID = '" & strReportID & "' "

                strView &= " UNION SELECT '" & strReportID & "' As RepID, " & _
                    " '010~'+MainID+'~01' As ColumnNo, MainDescr As ColumnName, " & _
                    " 0 As IsDefault, 'TSPC_'+MainID As FieldName, 'C' FieldType, 0 As FieldPrecision, 0 As FieldFormula, 0 As FieldWidth, 1 As FieldWrap, " & _
                    " 0 As TotalFormula, '' As FormulaField, '' As FormulaTypeDs, '' As TableColumn, '' As TableJoin, 0 As ShowCommercialInfo, 0 As recOrderBy,'' AS LinkOpen " & _
                    " From sysData22 Where GenID = '12' "

                strView &= " UNION SELECT '" & strReportID & "' As RepID, " & _
                    " '011~'+pGenRowID+'~01' As ColumnNo, MainDescr +' - ' +(Case When numVal3=2 Then 'Submission ' Else 'Start ' End) +'Target Date' As ColumnName, " & _
                    " 0 As IsDefault, " & _
                    " 'StartTGT_'+pGenRowID As FieldName, 'D' FieldType, 0 As FieldPrecision, 0 As FieldFormula, 12 As FieldWidth, 0 As FieldWrap, " & _
                    " 0 As TotalFormula, '' As FormulaField, '' As FormulaTypeDs, '' As TableColumn, '' As TableJoin, 0 As ShowCommercialInfo, 0 As recOrderBy,'' As LinkOpen " & _
                    " From GenMst Where GenID = '047' And recEnable = 1 And numVal3 in(2,3) "

                strView &= " UNION SELECT '" & strReportID & "' As RepID, " & _
                    " '011~'+pGenRowID+'~02' As ColumnNo, MainDescr +' - ' +(Case When numVal3=2 Then 'Approval ' When numVal3=3 Then 'Completion ' Else '' End) +'Target Date' As ColumnName, " & _
                    " (Case LocID When 'SYS' Then 1 Else 0 End) As IsDefault, " & _
                    " 'TGT_'+pGenRowID As FieldName, 'D' FieldType, 0 As FieldPrecision, 0 As FieldFormula, 12 As FieldWidth, 0 As FieldWrap, " & _
                    " 0 As TotalFormula, '' As FormulaField, '' As FormulaTypeDs, '' As TableColumn, '' As TableJoin, 0 As ShowCommercialInfo, 0 As recOrderBy,'' As LinkOpen " & _
                    " From GenMst Where GenID = '047' And recEnable = 1 " & _
                    " " & IIf(blnUserConfig Or LoadAll, "", " And LocID = 'SYS' ") & " "

                strView &= " UNION SELECT '" & strReportID & "' As RepID, " & _
                    "  '011~'+pGenRowID+'~11' As ColumnNo, MainDescr +' - ' +(Case When numVal3=2 Then 'Submission ' Else 'Start ' End) +'Actual Date' As ColumnName, " & _
                    " 0 As IsDefault, " & _
                    " 'StartAct_'+pGenRowID As FieldName, 'D' FieldType, 0 As FieldPrecision, 0 As FieldFormula, 12 As FieldWidth, 0 As FieldWrap, " & _
                    " 0 As TotalFormula, '' As FormulaField, '' As FormulaTypeDs, '' As TableColumn, '' As TableJoin, 0 As ShowCommercialInfo, 0 As recOrderBy,'' AS LinkOpen " & _
                    " From GenMst Where GenID = '047' And recEnable = 1 And numVal3 in(2,3) "

                strView &= " UNION SELECT '" & strReportID & "' As RepID, " & _
                    " '011~'+pGenRowID+'~12' As ColumnNo, MainDescr +' - ' +(Case When numVal3=2 Then 'Approval ' When numVal3=3 Then 'Completion ' Else '' End) +'Actual Date' As ColumnName, " & _
                    " (Case LocID When 'SYS' Then 1 Else 0 End) As IsDefault, " & _
                    " 'ACT_'+pGenRowID As FieldName, 'D' FieldType, 0 As FieldPrecision, 0 As FieldFormula, 12 As FieldWidth, 1 As FieldWrap, " & _
                    " 0 As TotalFormula, '' As FormulaField, '' As FormulaTypeDs, '' As TableColumn, '' As TableJoin, 0 As ShowCommercialInfo, 0 As recOrderBy,'' AS LinkOpen " & _
                    " From GenMst Where GenID = '047' And recEnable = 1 " & _
                    " " & IIf(blnUserConfig Or LoadAll, "", " And LocID = 'SYS' ") & " "


                strView &= " UNION SELECT '" & strReportID & "' As RepID, " & _
                    " '011~'+pGenRowID+'~22' As ColumnNo, MainDescr +' - Colors' As ColumnName, " & _
                    " (Case When numVal2 > 0 Then 1 Else 0 End) As IsDefault, " & _
                    " 'TnA_Color_'+pGenRowID As FieldName, 'C' FieldType, 0 As FieldPrecision, 0 As FieldFormula, 0 As FieldWidth, 1 As FieldWrap, " & _
                    " 0 As TotalFormula, '' As FormulaField, '' As FormulaTypeDs, '' As TableColumn, '' As TableJoin, 0 As ShowCommercialInfo, 0 As recOrderBy,'' As LinkOpen " & _
                    " From GenMst Where GenID = '047' And recEnable = 1 " & _
                    " " & IIf(blnUserConfig Or LoadAll, "", " And numVal2 > 0 ") & " "

                strView &= " UNION SELECT '" & strReportID & "' As RepID, " & _
                    " '011~'+pGenRowID+'~24' As ColumnNo, MainDescr +' - Components' As ColumnName, " & _
                    " (Case When numVal2 > 0 Then 1 Else 0 End) As IsDefault, " & _
                    " 'TnA_Component_'+pGenRowID As FieldName, 'C' FieldType, 0 As FieldPrecision, 0 As FieldFormula, 0 As FieldWidth, 1 As FieldWrap, " & _
                    " 0 As TotalFormula, '' As FormulaField, '' As FormulaTypeDs, '' As TableColumn, '' As TableJoin, 0 As ShowCommercialInfo, 0 As recOrderBy,'' AS LinkOpen " & _
                    " From GenMst Where GenID = '047' And recEnable = 1 " & _
                    " " & IIf(blnUserConfig Or LoadAll, "", " And numVal2 > 0 ") & " "

                strView &= " UNION SELECT '" & strReportID & "' As RepID, " & _
                    " '011~'+pGenRowID+'~29' As ColumnNo, MainDescr +' - Remarks' As ColumnName, " & _
                    " (Case When numVal2 > 0 Then 1 Else 0 End) As IsDefault, " & _
                    " 'Remarks_'+pGenRowID As FieldName, 'C' FieldType, 0 As FieldPrecision, 0 As FieldFormula, 0 As FieldWidth, 1 As FieldWrap, " & _
                    " 0 As TotalFormula, '' As FormulaField, '' As FormulaTypeDs, '' As TableColumn, '' As TableJoin, 0 As ShowCommercialInfo, 0 As recOrderBy,'' As LinkOpen " & _
                    " From GenMst Where GenID = '047' And recEnable = 1 " & _
                    " " & IIf(blnUserConfig Or LoadAll, "", " And numVal2 > 0 ") & " "

                strView &= " UNION SELECT '" & strReportID & "' As RepID, " & _
                    " '011~'+pGenRowID+'~06' As ColumnNo, MainDescr +' - ' +(Case When numVal3=2 Then 'Approval ' When numVal3=3 Then 'Completion ' Else '' End) +'Delayed Days' As ColumnName, " & _
                    " (Case LocID When 'SYS' Then 1 Else 0 End) As IsDefault, " & _
                    " 'DAY_'+pGenRowID As FieldName, 'N' FieldType, 0 As FieldPrecision, 0 As FieldFormula, 0 As FieldWidth, 1 As FieldWrap, " & _
                    " 0 As TotalFormula, '' As FormulaField, '' As FormulaTypeDs, '' As TableColumn, '' As TableJoin, 0 As ShowCommercialInfo, 0 As recOrderBy,'' AS LinkOpen " & _
                    " From GenMst Where GenID = '047' And recEnable = 1 " & _
                    " " & IIf(blnUserConfig Or LoadAll, "", " And LocID = 'SYS' ") & " "

                strView &= " UNION SELECT '" & strReportID & "' As RepID, " & _
                    " '011~'+pGenRowID+'~07' As ColumnNo, MainDescr +' - ' +(Case When numVal3=2 Then 'Submission ' Else 'Start ' End) +'Delayed Days' As ColumnName, " & _
                    " (Case LocID When 'SYS' Then 1 Else 0 End) As IsDefault, " & _
                    " 'DAYS_'+pGenRowID As FieldName, 'N' FieldType, 0 As FieldPrecision, 0 As FieldFormula, 0 As FieldWidth, 1 As FieldWrap, " & _
                    " 0 As TotalFormula, '' As FormulaField, '' As FormulaTypeDs, '' As TableColumn, '' As TableJoin, 0 As ShowCommercialInfo, 0 As recOrderBy,'' AS LinkOpen " & _
                    " From GenMst Where GenID = '047' And recEnable = 1 And numVal3 in(2,3) " & _
                    " " & IIf(blnUserConfig Or LoadAll, "", " And LocID = 'SYS' ") & " "

                strView &= " UNION SELECT '" & strReportID & "' As RepID, " & _
                    " '011~'+pGenRowID+'~08' As ColumnNo, MainDescr +' - Status' As ColumnName, " & _
                    " (Case LocID When 'SYS' Then 1 Else 0 End) As IsDefault, " & _
                    " 'STT_'+pGenRowID As FieldName, 'C' FieldType, 0 As FieldPrecision, 0 As FieldFormula, 0 As FieldWidth, 0 As FieldWrap, " & _
                    " 0 As TotalFormula, '' As FormulaField, '' As FormulaTypeDs, '' As TableColumn, '' As TableJoin, 0 As ShowCommercialInfo, 0 As recOrderBy,'' AS LinkOpen " & _
                    " From GenMst Where GenID = '047' And recEnable = 1 " & _
                    " " & IIf(blnUserConfig Or LoadAll, "", " And LocID = 'SYS' ") & " "

                strView &= " UNION SELECT '" & strReportID & "' As RepID, " & _
                    " '011~'+pGenRowID+'~18' As ColumnNo, MainDescr +' - Rescheduled Count' As ColumnName, " & _
                    " (Case LocID When 'SYS' Then 1 Else 0 End) As IsDefault, " & _
                    " 'TRC_'+pGenRowID As FieldName, 'N' FieldType, 0 As FieldPrecision, 0 As FieldFormula, 0 As FieldWidth, 1 As FieldWrap, " & _
                    " 0 As TotalFormula, '' As FormulaField, '' As FormulaTypeDs, '' As TableColumn, '' As TableJoin, 0 As ShowCommercialInfo, 0 As recOrderBy,'' AS LinkOpen " & _
                    " From GenMst Where GenID = '047' And recEnable = 1 " & _
                    " " & IIf(blnUserConfig Or LoadAll, "", " And LocID = 'SYS' ") & " "

                strView &= " UNION SELECT '" & strReportID & "' As RepID, " & _
                    " '011~'+pGenRowID+'~19' As ColumnNo, MainDescr +' - Failed Count' As ColumnName, " & _
                    " (Case LocID When 'SYS' Then 1 Else 0 End) As IsDefault, " & _
                    " 'AFC_'+pGenRowID As FieldName, 'N' FieldType, 0 As FieldPrecision, 0 As FieldFormula, 0 As FieldWidth, 1 As FieldWrap, " & _
                    " 0 As TotalFormula, '' As FormulaField, '' As FormulaTypeDs, '' As TableColumn, '' As TableJoin, 0 As ShowCommercialInfo, 0 As recOrderBy,'' AS LinkOpen " & _
                    " From GenMst Where GenID = '047' And recEnable = 1 And (numVal3 = 2 Or LocID = 'SYS') " & _
                    " " & IIf(blnUserConfig Or LoadAll, "", " And LocID = 'SYS' ") & " "

                strView &= " UNION SELECT '" & strReportID & "' As RepID, " & _
                    " '011~'+pGenRowID+'~18' As ColumnNo, MainDescr +' - Rejection Log' As ColumnName, " & _
                    " (Case LocID When 'SYS' Then 1 Else 0 End) As IsDefault, " & _
                    " 'TRL_'+pGenRowID As FieldName, 'C' FieldType, 0 As FieldPrecision, 0 As FieldFormula, 0 As FieldWidth, 0 As FieldWrap, " & _
                    " 0 As TotalFormula, '' As FormulaField, '' As FormulaTypeDs, '' As TableColumn, '' As TableJoin, 0 As ShowCommercialInfo, 0 As recOrderBy,'' AS LinkOpen " & _
                    " From GenMst Where GenID = '047' And recEnable = 1 " & _
                    " " & IIf(blnUserConfig Or LoadAll, "", " And LocID = 'SYS' ") & " "

                strView &= " UNION SELECT '" & strReportID & "' As RepID, " & _
                    " '011~'+pGenRowID+'~19' As ColumnNo, MainDescr +' - Rejection Log' As ColumnName, " & _
                    " (Case LocID When 'SYS' Then 1 Else 0 End) As IsDefault, " & _
                    " 'AFL_'+pGenRowID As FieldName, 'C' FieldType, 0 As FieldPrecision, 0 As FieldFormula, 0 As FieldWidth, 0 As FieldWrap, " & _
                    " 0 As TotalFormula, '' As FormulaField, '' As FormulaTypeDs, '' As TableColumn, '' As TableJoin, 0 As ShowCommercialInfo, 0 As recOrderBy,'' AS LinkOpen " & _
                    " From GenMst Where GenID = '047' And recEnable = 1 And (numVal3 = 2 Or LocID = 'SYS') " & _
                    " " & IIf(blnUserConfig Or LoadAll, "", " And LocID = 'SYS' ") & " "

                strView &= " ) "


            ElseIf strReportID = "120" Then            ' Quality Listbg
                strView = "(Select RepID, ColumnNo, ColumnName, " & _
                    " IsDefault, FieldName, FieldType, FieldPrecision, FieldFormula, FieldWidth, FieldWrap, " & _
                    " " & IIf(CommonFxn.GetValidationValue(53) > 0, "TotalFormula", "0 ") & " As TotalFormula," & _
                    " " & IIf(CommonFxn.GetValidationValue(53) > 0, "FormulaField", " '' ") & " as FormulaField, " & _
                    " ISNULL(FormulaTypeDs,'') As FormulaTypeDs, ISNULL(TableColumn,'') As TableColumn, ISNULL(TableJoin,'') As TableJoin, ShowCommercialInfo, recOrderBy,IsNull(LinkOpen,'') As LinkOpen " & _
                    " From sysRepConfig Where RepID = '" & strReportID & "' "

                strView &= " UNION SELECT '" & strReportID & "' As RepID, " & _
                    " '100~'+pGenRowID+'~01' As ColumnNo, MainDescr As ColumnName, " & _
                    " 0 As IsDefault, " & _
                    " 'QRParam_IsApplicable_'+pGenRowID As FieldName, 'C' FieldType, 0 As FieldPrecision, 0 As FieldFormula, 0 As FieldWidth, 0 As FieldWrap, " & _
                    " 0 As TotalFormula, '' As FormulaField, '' As FormulaTypeDs, '' As TableColumn, '' As TableJoin, 0 As ShowCommercialInfo, 0 As recOrderBy,'' AS LinkOpen " & _
                    " From GenMst Where GenID = '555' And recEnable = 1 "

                strView &= " UNION SELECT '" & strReportID & "' As RepID, " & _
                    " '100~'+pGenRowID+'~06' As ColumnNo, MainDescr + (CASE WHEN ISNULL(Abbrv,'') <> '' THEN ' - ' + Abbrv ELSE '' END) As ColumnName, " & _
                    " 0 As IsDefault, " & _
                    " 'QRParam_OptionSelected_'+pGenRowID As FieldName, 'C' FieldType, 0 As FieldPrecision, 0 As FieldFormula, 0 As FieldWidth, 0 As FieldWrap, " & _
                    " 0 As TotalFormula, '' As FormulaField, '' As FormulaTypeDs, '' As TableColumn, '' As TableJoin, 0 As ShowCommercialInfo, 0 As recOrderBy,'' AS LinkOpen " & _
                    " From GenMst Where GenID = '555' And recEnable = 1 "

                strView &= " UNION SELECT '" & strReportID & "' As RepID, " & _
                    " '100~'+pGenRowID+'~07' As ColumnNo, MainDescr +' - Remarks' As ColumnName, " & _
                    " 0 As IsDefault, " & _
                    " 'QRParam_Remarks_'+pGenRowID As FieldName, 'C' FieldType, 0 As FieldPrecision, 0 As FieldFormula, 0 As FieldWidth, 0 As FieldWrap, " & _
                    " 0 As TotalFormula, '' As FormulaField, '' As FormulaTypeDs, '' As TableColumn, '' As TableJoin, 0 As ShowCommercialInfo, 0 As recOrderBy,'' AS LinkOpen " & _
                    " From GenMst Where GenID = '555' And recEnable = 1 "

                strView &= " ) "
            ElseIf strReportID = "DIC_COL" Then            ' Language For Dictionary
                strView = "(Select RepID, ColumnNo, ColumnName, " & _
                   " IsDefault, FieldName, FieldType, FieldPrecision, FieldFormula, FieldWidth, FieldWrap, " & _
                   " " & IIf(CommonFxn.GetValidationValue(53) > 0, "TotalFormula", "0 ") & " As TotalFormula," & _
                   " " & IIf(CommonFxn.GetValidationValue(53) > 0, "FormulaField", " '' ") & " as FormulaField, " & _
                   " ISNULL(FormulaTypeDs,'') As FormulaTypeDs, ISNULL(TableColumn,'') As TableColumn, ISNULL(TableJoin,'') As TableJoin, ShowCommercialInfo, recOrderBy,IsNull(LinkOpen,'') As LinkOpen " & _
                   " From sysRepConfig Where RepID = '" & strReportID & "' "

                strView &= " UNION SELECT '" & strReportID & "' As RepID, " & _
                    " pGenRowID As ColumnNo, MainDescr As ColumnName, " & _
                    " 0 As IsDefault, " & _
                    " MainDescr+ '_' +pGenRowID As FieldName, 'C' FieldType, 0 As FieldPrecision, 0 As FieldFormula, 0 As FieldWidth, 0 As FieldWrap, " & _
                    " 0 As TotalFormula, '' As FormulaField, '' As FormulaTypeDs, '' As TableColumn, '' As TableJoin, 0 As ShowCommercialInfo, 0 As recOrderBy,'' AS LinkOpen " & _
                    " From GenMst Where GenID = '387' And recEnable = 1 "
                strView &= " ) "
            ElseIf strReportID = "VPO_InvL" Then            ' Language For Dictionary
                strView = "(Select RepID, ColumnNo, ColumnName, " & _
                   " IsDefault, FieldName, FieldType, FieldPrecision, FieldFormula, FieldWidth, FieldWrap, " & _
                   " " & IIf(CommonFxn.GetValidationValue(53) > 0, "TotalFormula", "0 ") & " As TotalFormula," & _
                   " " & IIf(CommonFxn.GetValidationValue(53) > 0, "FormulaField", " '' ") & " as FormulaField, " & _
                   " ISNULL(FormulaTypeDs,'') As FormulaTypeDs, ISNULL(TableColumn,'') As TableColumn, ISNULL(TableJoin,'') As TableJoin, ShowCommercialInfo, recOrderBy,IsNull(LinkOpen,'') As LinkOpen " & _
                   " From sysRepConfig Where RepID = '" & strReportID & "' "

                strView &= " UNION SELECT '" & strReportID & "' As RepID, " & _
                      " '011~'+pGenRowID+'~1' As ColumnNo, MainDescr +' - Rate' As ColumnName, " & _
                      " 0 As IsDefault, " & _
                      " 'TaxRate_'+pGenRowID As FieldName, 'N' FieldType, 0 As FieldPrecision, 0 As FieldFormula, 0 As FieldWidth, 1 As FieldWrap, " & _
                      " 0 As TotalFormula, '' As FormulaField, '' As FormulaTypeDs, '' As TableColumn, '' As TableJoin, 0 As ShowCommercialInfo, 0 As recOrderBy,'' AS LinkOpen " & _
                      " From GenMst Where GenID = '115' And recEnable = 1 "

                strView &= " UNION SELECT '" & strReportID & "' As RepID, " & _
                    " '011~'+pGenRowID+'~2' As ColumnNo, MainDescr +' - (Amt.)' As ColumnName, " & _
                    " 0 As IsDefault, " & _
                    " 'TaxAmt_'+pGenRowID As FieldName, 'N' FieldType, 0 As FieldPrecision, 0 As FieldFormula, 0 As FieldWidth, 1 As FieldWrap, " & _
                    " 0 As TotalFormula, '' As FormulaField, '' As FormulaTypeDs, '' As TableColumn, '' As TableJoin, 0 As ShowCommercialInfo, 0 As recOrderBy,'' AS LinkOpen " & _
                    " From GenMst Where GenID = '115' And recEnable = 1 "
                strView &= " ) "
            Else
                strView = "sysRepConfig"
            End If
            ' -------------------------------------------------------------------------

            ' --------- Load Columns --------------------------------------------------
            strSql = " SELECT sys.ColumnNo, sys.ColumnName, sys.FieldName, sys.IsDefault, " & _
                " sys.FieldType, sys.FieldPrecision, sys.FieldFormula, sys.FieldWidth, sys.FieldWrap, " & _
                " " & IIf(CommonFxn.GetValidationValue(53) > 0, "sys.TotalFormula", "0") & " As TotalFormula," & _
                " " & IIf(CommonFxn.GetValidationValue(53) > 0, "sys.FormulaField", " '' ") & " As FormulaField," & _
                " ISNULL(us.SeqNo,9999) As SeqNo, ISNULL(us.OrderbySeq,0) As OrderbySeq, " & _
                " FormulaType = (CASE WHEN ISNULL(us.FormulaType, 0) > 0 THEN ISNULL(us.FormulaType, 0) ELSE ISNULL(sd.numVal1,0) END), " & _
                " ISNULL(sd.AddonInfo,'') As FormulaTypeDs, " & _
                " (CASE WHEN ISNULL(sys.TableColumn, '') <> '' THEN ISNULL(sys.TableColumn, '') ELSE sys.FieldName END) As TableColumn, " & _
                " ISNULL(sys.TableJoin,'') As TableJoin, ISNULL(sys.recOrderBy, 0) As recOrderBy,IsNull(sys.LinkOpen,'') AS LinkOpen " & _
                " FROM " & strView & " sys "

            If Trim(strURepID) <> "" Then
                strSql &= " " & IIf(blnUserConfig And Not LoadAll, " INNER ", " LEFT ") & " JOIN userRepColumn us " & _
                    "           On us.RepID = sys.RepID " & _
                    "               And us.ColumnNo = sys.ColumnNo " & _
                    "               And us.URepID = '" & strURepID & "' "
            Else
                strSql &= " " & IIf(blnUserConfig And Not LoadAll, " INNER ", " LEFT ") & " JOIN userRepConfig us " & _
                    "           On us.RepID = sys.RepID " & _
                    "               And us.ColumnNo = sys.ColumnNo " & _
                    "               And us.UserID = '" & strUserID & "' "
            End If

            strSql &= " LEFT JOIN sysData22 sd On sd.GenID + '~' + sd.MainID + '~' + sd.SubID = sys.FormulaTypeDs "

            strSql &= " WHERE sys.RepID = '" & strReportID & "' " & _
                " " & IIf(blnUserConfig Or LoadAll, "", " And sys.IsDefault = 1 ") & " " & _
                " " & IIf(Not blnShowCommercialInfo, " And sys.ShowCommercialInfo < 1 ", "") & " " & _
                " ORDER BY SeqNo Asc, sys.ColumnNo Asc, ColumnName Asc "
            ' -------------------------------------------------------------------------

            ' --------- Load Order by String ------------------------------------------
            strSql &= "         " & Chr(253) & "            " & _
                " SELECT sys.FieldName " & _
                " FROM " & strView & " sys   "

            If Trim(strURepID) <> "" Then
                strSql &= " INNER JOIN userRepColumn us on us.RepID = sys.RepID " & _
                    "               And us.ColumnNo = sys.ColumnNo " & _
                    "               And us.URepID = '" & strURepID & "' " & _
                    "               And us.OrderBySeq > 0 "
            Else
                strSql &= " INNER JOIN userRepConfig us on us.RepID = sys.RepID " & _
                    "               And us.ColumnNo = sys.ColumnNo " & _
                    "               And us.UserID = '" & strUserID & "' " & _
                    "               And us.OrderBySeq > 0 "
            End If
            strSql &= " WHERE sys.RepID = '" & strReportID & "' " & _
                " /* " & IIf(LoadAll, "", " And sys.IsDefault = 1 ") & " */ " & _
                 " " & IIf(Not blnShowCommercialInfo, " And sys.ShowCommercialInfo < 1 ", "") & " " & _
                " ORDER BY OrderBySeq Asc "
            ' -------------------------------------------------------------------------
            ds = CommonFxn.GetData(strSql)
            GetUserColumn = ds.Tables(0)

            ' --------- Build Order by String -----------------------------------------
            OrderByString = ""
            For intLoop = 0 To ds.Tables(1).Rows.Count - 1
                OrderByString &= IIf(Trim(OrderByString) = "", "", ",") _
                    & ds.Tables(1).Rows(intLoop).Item("FieldName")
            Next
            ' -------------------------------------------------------------------------
        End Function

        Public Function GetMultiSelectionHelp(ByVal sField As String, ByVal sSelectedValue As String, Optional ByVal sOuter As String = "") As String
            Dim sSQL As String
            If Trim(sField) = "" Or Trim(sSelectedValue) = "" Then Return ""

            sSQL = " And  " & sField & " "
            If InStr(Trim(LCase(sSelectedValue)), "null") > 0 Then
                sSQL &= " is null "
            Else : sSQL &= " in(" & Trim(sSelectedValue) & ") "
            End If

            If Trim(sOuter) <> "" Then sSQL = " And " & Replace(sOuter, "##WHERE##", sSQL)

            Return sSQL
        End Function

        Public Function GetMultiSelectionHelpEx(ByVal sSQL As String, ByVal sSelectedValue As String) As String
            Dim sWhere As String
            If Trim(sSQL) = "" Or Trim(sSelectedValue) = "" Then Return ""

            sWhere = ""
            If InStr(Trim(LCase(sSelectedValue)), "null") > 0 Then
                sWhere = " is null "
            Else : sWhere = " in(" & Trim(sSelectedValue) & ") "
            End If

            sSQL = " And " & Replace(sSQL, "##WHERE##", sWhere)
            Return sSQL
        End Function
        Public Function GetMultiSelectionHelpEx2(ByVal sField As String, ByVal sField2 As String, ByVal sSelectedValue As String, Optional ByVal sOuter As String = "", Optional ByVal sType As String = "OR") As String
            Dim sSQL, sFilter As String
            If Trim(sField) = "" OrElse Trim(sSelectedValue) = "" Then Return ""

            sFilter = ""
            If InStr(Trim(LCase(sSelectedValue)), "null") > 0 Then
                sFilter &= " is null "
            Else : sFilter &= " in(" & Trim(sSelectedValue) & ") "
            End If
            sSQL = " And ( " & sField & " " & sFilter
            If Trim(sField2) <> "" Then
                sSQL &= " " & Trim(sType) & " " & sField2 & " " & sFilter
            End If
            sSQL &= " )"

            If Trim(sOuter) <> "" Then sSQL = " And " & Replace(sOuter, "##WHERE##", sSQL)

            Return sSQL
        End Function


#End Region
#Region "Convert Color For Report"
        Public Function ColorName2Code(ByVal strColorName As String, Optional ByVal ColorName As Boolean = True, Optional ByVal IsOpenExcel As Boolean = False) As String
            Dim cc As New System.Drawing.ColorConverter
            Dim cn As System.Drawing.Color
            If ColorName OrElse Trim(strColorName) = "" Then Return strColorName
            If Not strColorName.StartsWith("#") Then strColorName = "#" & strColorName

            Try
                cn = cc.ConvertFromString(strColorName)
                If Not IsOpenExcel Then
                    Return System.Drawing.ColorTranslator.ToOle(cn).ToString()
                Else
                    Return cn.ToArgb.ToString("x8")
                End If
            Catch ex As Exception
                Return ""
            End Try
        End Function
#End Region

#Region " Save & Get Form Settings "
        Public Enum FormContentShow
            NoShow = 0
            Collapse = 1
            Expand = 2
            NotDefined = -1
        End Enum
        Public Function SaveFormConfig(ByVal strFormID As String, ByVal strContentID As String, ByVal intNewSetting As FormContentShow, Optional ByVal SeqNo As Integer = 0) As Boolean
            Dim strQry As String
            Dim dsSFC As DataSet
            ' --- Check if User has settings -------------------------
            strQry = "Select ContentID From userFormConfig " & _
                " Where FormID = '" & Trim(Replace(strFormID, "'", "''")) & "' " & _
                "       And ContentID = '" & Trim(Replace(strContentID, "'", "''")) & "' " & _
                "       And pUserID = '" & Trim(CommonFxn.User.ID) & "' "
            dsSFC = CommonFxn.GetData(strQry)
            ' --------------------------------------------------------

            If dsSFC.Tables(0).Rows.Count < 1 Then  ' Insert
                strQry = "insert Into userFormConfig (pUserID, FormID, ContentID, ShowNoShow) " & _
                    " Values ('" & Trim(CommonFxn.User.ID) & "', " & _
                    " '" & Trim(Replace(strFormID, "'", "''")) & "', " & _
                    " '" & Trim(Replace(strContentID, "'", "''")) & "', " & _
                    " '" & intNewSetting & "') "
                If CommonFxn.ExecuteQuery(strQry) < 0 Then Return False
            Else                                    ' Update
                strQry = "Update userFormConfig set ShowNoShow = '" & intNewSetting & "' " & _
                    " Where FormID = '" & Trim(Replace(strFormID, "'", "''")) & "' " & _
                    "           And ContentID = '" & Trim(Replace(strContentID, "'", "''")) & "' " & _
                    "           And pUserID = '" & Trim(CommonFxn.User.ID) & "' "
                If CommonFxn.ExecuteQuery(strQry) < 0 Then Return False
            End If
            Return True
        End Function
        Public Function ResetFormConfig(ByVal strFormID As String, Optional ByVal strWhere As String = "", Optional ByVal strUser As String = "") As Boolean
            Dim strQry As String
            If Trim(strUser) = "" Then strUser = Trim(CommonFxn.User.ID)
            strQry = "Delete userFormConfig " & _
                " Where FormID = '" & Trim(Replace(strFormID, "'", "''")) & "' " & _
                "           And pUserID " & IIf(Trim(strUser) = "SYS", "is null", " = '" & Trim(strUser) & "'") & " "
            If Trim(strWhere) <> "" Then strQry &= " And " & Trim(strWhere)
            If CommonFxn.ExecuteQuery(strQry) < 0 Then Return False
            Return True
        End Function
        Public Function ResetFormConfigDetail(ByVal strRFFormID As String, ByVal strRFContentID As String, Optional ByVal strWhere As String = "") As Boolean
            Dim strQry As String
            strQry = "Delete UserFormConfigDetail " & _
                " Where FormID = '" & Trim(Replace(strRFFormID, "'", "''")) & "' " & _
                "           And ContentID = '" & Trim(Replace(strRFContentID, "'", "''")) & "' " & _
                "           And UserID = '" & Trim(CommonFxn.User.ID) & "' "
            If Trim(strWhere) <> "" Then strQry &= " And " & Trim(strWhere)
            If CommonFxn.ExecuteQuery(strQry) < 0 Then Return False
            Return True
        End Function
        Public Function GetFormConfigHiddenCount(ByVal strFormID As String) As Integer
            Dim dtFS As DataTable
            dtFS = GetFormConfig(strFormID, "sys.IsApplicable > 0 And sys.ShowNoShow = 0")
            Return dtFS.Rows.Count
        End Function
        Public Function GetFormConfig(ByVal strFormID As String, Optional ByVal strWhere As String = "") As DataTable
            Dim dsFS As DataSet
            Dim strView, strQry As String
            strView = "Select sys.FormID, sys.FormDs, sys.ContentID, sys.OptionID, sys.ConfigString, " & _
                " ContentDs = (Case ISNULL(opt.OptionName,'') When '' Then sys.ContentDs Else ISNULL(opt.OptionName,sys.ContentDs) End), " & _
                " ISNULL(ur.ShowNoShow,ISNULL(DefUr.ShowNoShow,sys.ShowNoShow)) As ShowNoShow, " & _
                " ISNULL(ur.SeqNo,ISNULL(DefUr.SeqNo,sys.SeqNo)) As SeqNo, " & _
                " IsApplicable = (Case When lTrim(rTrim(sys.OptionID)) = '' Or ua.OptionID is not null Then 1 Else 0 End) " & _
                " From sysFormConfig sys " & _
                " Left Join userFormConfig DefUr on DefUr.FormID = sys.FormID And DefUr.ContentID = sys.ContentID " & _
                "           And DefUr.pUserID = '" & Trim(CommonFxn.Company.Company.Item("DefaultSettingUserID")) & "' " & _
                " Left Join userFormConfig ur on ur.FormID = sys.FormID And ur.ContentID = sys.ContentID " & _
                "           And ur.pUserID = '" & Trim(CommonFxn.User.ID) & "' " & _
                " Left Join userRight ua on ua.OptionID = sys.OptionID And ua.UserID = '" & Trim(CommonFxn.User.ID) & "' " & _
                " Left Join OptionTable opt on opt.OptionID = sys.OptionID " & _
                " Where sys.FormID = '" & Trim(Replace(strFormID, "'", "''")) & "' "

            strQry = "Select sys.FormID, sys.FormDs, sys.ContentID, sys.OptionID, sys.ConfigString, " & _
                " sys.ContentDs, sys.ShowNoShow, sys.SeqNo, sys.IsApplicable  " & _
                " From (" & strView & ") sys " & _
                " Where 1=1 "
            If Trim(strWhere) <> "" Then strQry &= " And " & Trim(strWhere)
            strQry &= " Order by SeqNo, sys.ContentID "
            dsFS = CommonFxn.GetData(strQry)
            Return dsFS.Tables(0)
        End Function
        Public Function GetFormConfig(ByVal dtFS As DataTable, ByVal strContentID As String) As FormContentShow
            Dim drFS() As DataRow
            If IsNothing(dtFS) Then Return FormContentShow.Collapse
            drFS = dtFS.Select("ContentID = '" & Trim(strContentID) & "'")
            If drFS.Length < 1 Then Return FormContentShow.Collapse
            If drFS(0).Item("IsApplicable") < 1 Then Return FormContentShow.NoShow
            Return drFS(0).Item("ShowNoShow")
        End Function
        Public Function GetFormConfigObjectDetail(ByVal strFormID As String, ByVal strContentID As String, Optional ByVal strWhere As String = "", Optional ByVal LoadAll As Boolean = False) As DataTable
            Dim strQry As String
            strQry = " Select sysD.FormID, sysD.ContentID, sysC.ContentDs, sysD.ObjID, sysD.ObjType, sysD.ObjCaption, sysD.ParamInfoPOS, " & _
                " ISNULL(ur.ShowNoShow,ISNULL(DefUr.ShowNoShow,sysD.ShowNoShow)) As ShowNoShow, " & _
                " ISNULL(ur.SeqNo,ISNULL(DefUr.SeqNo,sysD.SeqNo)) As SeqNo, sysD.AddonValue, sysC.AddonValue As BaseQueryType, " & _
                " ISNULL(ur.DefaultValue,ISNULL(DefUr.DefaultValue,sysD.DefaultValue)) As DefaultValue, " & _
                " ISNULL(ur.DefaultValue1,ISNULL(DefUr.DefaultValue1,sysD.DefaultValue1)) As DefaultValue1, " & _
                " ISNULL(ur.DefaultValue2,ISNULL(DefUr.DefaultValue2,sysD.DefaultValue2)) As DefaultValue2, " & _
                " ISNULL(ur.DefaultValue3,ISNULL(DefUr.DefaultValue3,sysD.DefaultValue3)) As DefaultValue3, " & _
                " sysD.DefaultValue As sysDefaultValue, sysD.DefaultValue As sysDefaultValue1, " & _
                " sysD.DefaultValue As sysDefaultValue2, sysD.DefaultValue As sysDefaultValue3 " & _
                " From sysFormConfigDetail sysD " & _
                " Inner Join sysFormConfig sysC on sysC.FormID = sysD.FormID And sysC.ContentID = sysD.ContentID " & _
                " Left Join userFormConfigDetail DefUr on DefUr.FormID = sysD.FormID And DefUr.ContentID = sysD.ContentID And DefUr.ObjID = sysD.ObjID " & _
                "	            And DefUr.UserID " & IIf(Trim(CommonFxn.Company.Company.Item("DefaultSettingUserID")) = "", "is null", " = '" & Trim(CommonFxn.Company.Company.Item("DefaultSettingUserID")) & "'") & " " & _
                " Left Join userFormConfigDetail ur on ur.FormID = sysD.FormID And ur.ContentID = sysD.ContentID  and ur.ObjID = sysD.ObjID " & _
                "	            And ur.UserID = '" & Trim(CommonFxn.User.ID) & "'   " & _
                " Where sysD.FormID = '" & Trim(strFormID) & "' And sysD.ContentID = '" & Trim(strContentID) & "' "

            If Not LoadAll Then strQry &= " And ISNULL(ur.ShowNoShow,ISNULL(DefUr.ShowNoShow,sysD.ShowNoShow)) > 0 "

            strQry = " Select sys.FormID, sys.ContentID, sys.ContentDs, sys.ObjID, sys.ObjType, sys.ObjCaption, sys.ParamInfoPOS, " & _
                " sys.ShowNoShow, sys.SeqNo, sys.AddonValue, sys.BaseQueryType, " & _
                " DefaultValue = (Case When sys.ShowNoShow > 0 Then sys.DefaultValue Else sys.sysDefaultValue End), " & _
                " DefaultValue1 = (Case When sys.ShowNoShow > 0 Then sys.DefaultValue1 Else sys.sysDefaultValue1 End), " & _
                " DefaultValue2 = (Case When sys.ShowNoShow > 0 Then sys.DefaultValue2 Else sys.sysDefaultValue2 End), " & _
                " DefaultValue3 = (Case When sys.ShowNoShow > 0 Then sys.DefaultValue3 Else sys.sysDefaultValue3 End) " & _
                " From (" & strQry & ") sys Where 1=1 "
            If Trim(strWhere) <> "" Then strQry &= " And " & Trim(strWhere)
            strQry &= " Order By sys.SeqNo, sys.ObjID "
            Return CommonFxn.GetData(strQry).Tables(0)
        End Function
        Public Function GetFormConfigObjectDetail(ByVal dtFS As DataTable, ByVal intObjID As Integer, Optional ByRef DefaultValue1 As String = "", Optional ByRef DefaultValue2 As String = "", Optional ByRef DefaultValue3 As String = "", Optional ByRef ObjCaption As String = "") As String
            Dim drFS() As DataRow
            If IsNothing(dtFS) Then Return ""
            drFS = dtFS.Select("ObjID = " & intObjID & "")
            If drFS.Length < 1 Then Return ""
            DefaultValue1 = drFS(0).Item("DefaultValue1")
            DefaultValue2 = drFS(0).Item("DefaultValue2")
            DefaultValue3 = drFS(0).Item("DefaultValue3")
            ObjCaption = drFS(0).Item("ObjCaption")
            Return drFS(0).Item("DefaultValue")
        End Function
#End Region

#Region " Save & Get Tab View Settings "
        Public Function SaveTabConfig(ByVal strFormID As String, ByVal intNewSetting As Integer) As Boolean
            Dim strQry As String
            Dim dsSTC As DataSet
            ' --- Check if User has settings -------------------------
            strQry = "Select FormID From userTabViewConfig " & _
                " Where FormID = '" & Trim(Replace(strFormID, "'", "''")) & "' " & _
                "       And UserID = '" & Trim(CommonFxn.User.ID) & "' "
            dsSTC = CommonFxn.GetData(strQry)
            ' --------------------------------------------------------

            If dsSTC.Tables(0).Rows.Count < 1 Then  ' Insert
                strQry = "insert Into userTabViewConfig (UserID, FormID, TabView) " & _
                    " Values ('" & Trim(CommonFxn.User.ID) & "', " & _
                    " '" & Trim(Replace(strFormID, "'", "''")) & "', " & _
                    " '" & intNewSetting & "') "
                If CommonFxn.ExecuteQuery(strQry) < 0 Then Return False
            Else                                    ' Update
                strQry = "Update userTabViewConfig set TabView = '" & intNewSetting & "' " & _
                    " Where FormID = '" & Trim(Replace(strFormID, "'", "''")) & "' " & _
                    "           And UserID = '" & Trim(CommonFxn.User.ID) & "' "
                If CommonFxn.ExecuteQuery(strQry) < 0 Then Return False
            End If
            Return True
        End Function
        Public Function GetTabConfig(ByVal strFormID As String) As Integer
            Dim dsFS As DataSet
            Dim strQry As String
            strQry = "Select sys.FormID,  ISNULL(ur.TabView,ISNULL(DefUr.TabView,sys.TabView)) As TabView " & _
                " From sysTabViewConfig sys " & _
                " Left Join userTabViewConfig DefUr on DefUr.FormID = sys.FormID " & _
                "           And DefUr.UserID = '" & Trim(CommonFxn.Company.Company.Item("DefaultSettingUserID")) & "' " & _
                " Left Join userTabViewConfig ur on ur.FormID = sys.FormID " & _
                "           And ur.UserID = '" & Trim(CommonFxn.User.ID) & "' " & _
                " Where sys.FormID = '" & Trim(Replace(strFormID, "'", "''")) & "' "

            dsFS = CommonFxn.GetData(strQry)
            If dsFS.Tables(0).Rows.Count < 1 Then Return 0
            Return Val(dsFS.Tables(0).Rows(0).Item("TabView"))
        End Function
#End Region
#Region " Build Selection Criteria Form "
#Region " Build Content "
        Public Function BuildSelectionCriteriaContent(ByVal strSCFormID As String, ByVal intSCContentType As Int16, ByVal strSCContentID As String, Optional ByVal strSCOptionID As String = "", Optional ByVal strQAAddURL As String = "") As String

            ' --- Check User's Access Rights -----------------------------
            If Trim(strSCOptionID) <> "" And Not CommonFxn.GetOption(Mid(strSCOptionID, 1, 6)) Then
                Return "You do not have access rights for the module."
            End If
            ' ------------------------------------------------------------
            Dim intSCLoop, intSCIdx As Integer
            Dim strSCBaseQry, strDisplayString, strSCValue As String
            Dim dtObj As DataTable

            ' --- Load Content Settings ----------------------------------
            dtObj = GetFormConfigObjectDetail(strSCFormID, strSCContentID)
            If dtObj.Rows.Count < 1 Then
                Return "The information that you are trying to access is not available at the moment.<br /><br />Please try after sometime or Contact your administrator."
            End If
            ' ------------------------------------------------------------

            ' == Display Data =========================================================================================
            strSCBaseQry = BuildBaseQuery(dtObj.Rows(0).Item("BaseQueryType"))
            intSCIdx = 0
            ' --- Put Object Rows -----------------------------------------
            strDisplayString = "<table id='tblSelectionCriteria" & strSCContentID & "' " _
                & " name='tblSelectionCriteria" & strSCContentID & "' border='0' " _
                & " cellpadding='1' cellspacing='0' width='" & IIf(intSCContentType = 0, "360px", "100%") & "' >"
            For intSCLoop = 0 To dtObj.Rows.Count - 1
                strSCValue = MakeHTMLString(dtObj.Rows(intSCLoop), strSCBaseQry, intSCIdx)
                If Trim(strSCValue) <> "" Then intSCIdx += 1
                strDisplayString &= strSCValue
            Next
            ' ------------------------------------------------------------

            ' --- Put Add & View Buttons ---------------------------------
            strDisplayString &= "<tr>"
            strDisplayString &= "<td nowrap valign='bottom' align='left' class='BorderLeft BorderTop BorderBottom'>"
            strDisplayString &= "<input type='button' name='btnQAReset' id='btnQAReset' value='Reset' " _
                & " class='InputButtonBorder XXSmall' style='width: 65px; height: 20px; margin-Top:4px; margin-left:4px;' " _
                & " onclick='ResetQAConfig(" & Chr(34) & Trim(strSCContentID) & Chr(34) & ")' />"
            strDisplayString &= "&nbsp;</td>"
            strDisplayString &= "<td nowrap colspan='3' valign='bottom' align='right' class='BorderRight BorderTop BorderBottom'>"
            If intSCContentType = 0 And CommonFxn.GetOption(strSCOptionID) And Trim(strQAAddURL) <> "" Then
                strDisplayString &= "<input type='button' name='btnQAAdd' id='btnQAAdd' value='Add' " _
                    & " class='InputButtonBorder XXSmall' style='width: 65px; height: 20px; margin-Top:4px; margin-right:4px;' " _
                    & " onclick='OpenFormParam(" & Chr(34) & Trim(strQAAddURL) & Chr(34) & ", 0, " & Chr(34) & Chr(34) & ", " & Chr(34) & Chr(34) & ")' />"
            End If
            strDisplayString &= "<input type='button' name='btnQAView' id='btnQAView' value='View' " _
                & " class='InputButtonBorder XXSmall' style='width: 65px; height: 20px; margin-Top:4px; margin-right:4px;' " _
                & " onclick='" & IIf(intSCContentType = 1, "SaveConfig(1)", "QuickAccessView(" & Chr(34) & Trim(strSCContentID) & Chr(34) & ")") & "' />"
            If intSCContentType = 1 Then
                strDisplayString &= "<input type='button' name='btnQAConfig' id='btnQAConfig' value='Config' " _
                        & " class='InputButtonBorder XXSmall' style='width: 65px; height: 20px; margin-Top:4px; margin-right:4px;' " _
                        & " onclick='SaveConfig(2)' />"
            End If
            strDisplayString &= "</td>"
            strDisplayString &= "</tr>"
            ' ------------------------------------------------------------
            strDisplayString &= "</table>"
            ' =========================================================================================================

            Return strDisplayString
        End Function
        Public Function MakeHTMLString(ByVal drRow As DataRow, ByVal strBaseQry As String, ByVal rowNumber As Integer) As String
            Dim strInnerHtml, strQuery, strValue, strSpecialFieldPrefix, strWidthColSpan As String
            Dim dtVal As DataTable
            Dim intCount As Integer
            Dim arrAddOn() As String
            strInnerHtml = "<tr>"
            ' ------------------------------------------------------------

            ' --- Put Caption & Obj IDs -----------------------------------
            strInnerHtml &= "<td nowrap width='1%' valign='middle' align='left' class='BorderLeft BorderTop BorderRight questext'>"
            strInnerHtml &= "&nbsp;" & Trim(drRow.Item("objCaption"))
            '
            strInnerHtml &= "<span style='display:none'>" & rowNumber & "." _
                & "<input type='text' name='hdObjID" & Trim(drRow.Item("ContentID")) & "' id='hdobjID" & Trim(drRow.Item("ContentID")) & "' value='" & drRow.Item("objID") & "' />" _
                & "<input type='text' name='hdObjType" & Trim(drRow.Item("ContentID")) & "' id='hdobjType" & Trim(drRow.Item("ContentID")) & "' value='" & Trim(drRow.Item("objType")) & "' />"
            If InStr("__TXT__TXTNUM__", "_" & Trim(drRow.Item("objType")) & "_") < 1 Then   '' DT__DTP__
                strInnerHtml &= "<input type='text' name='hdObjVal" & Trim(drRow.Item("ContentID")) & "' id='hdObjVal" & Trim(drRow.Item("ContentID")) & "' " _
                        & " value='" & Trim(Replace(drRow.Item("DefaultValue"), "'", "&#39;")) & "' style='width:50px' />"
            End If
            If InStr("__CHKNUM__MS__", "_" & Trim(drRow.Item("objType")) & "_") < 1 Then    '' DTP__
                strInnerHtml &= "<input type='text' name='hdObjVal1" & Trim(drRow.Item("ContentID")) & "' id='hdObjVal1" & Trim(drRow.Item("ContentID")) & "' " _
                        & " value='" & Trim(Replace(drRow.Item("DefaultValue1"), "'", "&#39;")) & "' style='width:50px' />"
            End If
            If InStr("__CBOT__", "_" & Trim(drRow.Item("objType")) & "_") < 1 Then          '' CBOD__CBOP__
                strInnerHtml &= "<input type='text'  name='hdObjVal2" & Trim(drRow.Item("ContentID")) & "' id='hdObjVal2" & Trim(drRow.Item("ContentID")) & "' " _
                & " value='" & Trim(Replace(drRow.Item("DefaultValue2"), "'", "&#39;")) & "' style='width:50px' />"
            End If
            If InStr("__", "_" & Trim(drRow.Item("objType")) & "_") < 1 Then                '' CBOP__
                strInnerHtml &= "<input type='text'  name='hdObjVal3" & Trim(drRow.Item("ContentID")) & "' id='hdObjVal3" & Trim(drRow.Item("ContentID")) & "' " _
                        & " value='" & Trim(Replace(drRow.Item("DefaultValue3"), "'", "&#39;")) & "' style='width:50px' />"
            End If
            strInnerHtml &= "</span></td>"
            ' ------------------------------------------------------------
            Select Case Trim(drRow.Item("objType"))
                Case "CBO", "TXT", "TXTNUM", "CHK", "CHKNUM", "RD", "DT", "DTP"
                    strWidthColSpan = "width='99%' colspan='3'"
                Case "CBOT", "CBOD", "CBOP"
                    strWidthColSpan = "width='49%' colspan='1'"
                Case "MS"
                    strWidthColSpan = "width='98%' colspan='2'"
                Case Else
                    Return ""
            End Select
            ' --- Put Column 1 --------------------------------------------
            strInnerHtml &= "<td nowrap " & strWidthColSpan & " valign='middle' align='left' class='BorderTop BorderRight questext'>"
            strSpecialFieldPrefix = Trim(drRow.Item("ContentID")) & Format(drRow.Item("objID"), "0")
            Select Case Trim(drRow.Item("objType"))
                Case "CBO", "CBOT", "CBOD", "CBOP"
                    strValue = "javascript:SetComboValueNText(GetValueObj(" & Chr(34) & "hdObjCbo" & strSpecialFieldPrefix & "" & Chr(34) & "), " _
                        & " GetValueObj(" & Chr(34) & "hdObjVal" & Trim(drRow.Item("ContentID")) & "" & Chr(34) & "), " _
                        & " GetValueObj(" & Chr(34) & "hdObjVal1" & Trim(drRow.Item("ContentID")) & "" & Chr(34) & "), " & rowNumber & ")"

                    If InStr(drRow.Item("AddOnValue"), "#$|") > 0 Then
                        strQuery = Replace(Mid(drRow.Item("AddOnValue"), 4), "##BASEQUERY##", "" & strBaseQry & "")
                        dtVal = CommonFxn.GetData(strQuery).Tables(0)
                        strInnerHtml &= BuildHTMLCombo(dtVal, "hdObjCbo" & strSpecialFieldPrefix, drRow.Item("DefaultValue"), strValue, intCount)
                    Else
                        strInnerHtml &= BuildHTMLCombo(drRow.Item("AddOnValue"), "hdObjCbo" & strSpecialFieldPrefix, drRow.Item("DefaultValue"), strValue, intCount)
                    End If
                    If intCount < 2 Then Return ""
                Case "TXT"
                    strInnerHtml &= BuildHTMLTextField("hdObjVal" & Trim(drRow.Item("ContentID")) & "", Trim(drRow.Item("DefaultValue")), rowNumber)
                Case "TXTNUM"
                    strInnerHtml &= BuildHTMLNumericTextField("hdObjVal" & Trim(drRow.Item("ContentID")) & "", Trim(drRow.Item("DefaultValue")), rowNumber)
                    If Trim(drRow.Item("AddOnValue")) <> "" Then strInnerHtml &= "&nbsp;" & Trim(drRow.Item("AddOnValue"))
                Case "CHK", "CHKNUM"
                    arrAddOn = Trim(drRow.Item("AddOnValue")).Split("|")
                    strInnerHtml &= "<input type='checkbox' name='hdObjChk" & strSpecialFieldPrefix & "' id='hdObjChk" & strSpecialFieldPrefix & "' " _
                            & " " & IIf(Val(drRow.Item("DefaultValue")) > 0, " checked ", "") & " " _
                            & " onclick='SetCheckBoxValue(GetValueObj(" & Chr(34) & "hdObjChk" & strSpecialFieldPrefix & "" & Chr(34) & "), GetValueObj(" & Chr(34) & "hdObjVal" & Trim(drRow.Item("ContentID")) & "" & Chr(34) & "), " & rowNumber & ")' />" _
                        & "&nbsp;<a class='questext' href='javascript:SetCheckBoxValue(GetValueObj(" & Chr(34) & "hdObjChk" & strSpecialFieldPrefix & "" & Chr(34) & "), GetValueObj(" & Chr(34) & "hdObjVal" & Trim(drRow.Item("ContentID")) & "" & Chr(34) & "), " & rowNumber & ", true)'>" _
                            & Trim(arrAddOn(0)) & "</a>"
                    If Trim(drRow.Item("objType")) = "CHKNUM" Then
                        strInnerHtml &= "&nbsp;" & BuildHTMLNumericTextField("hdObjVal1" & Trim(drRow.Item("ContentID")) & "", Trim(drRow.Item("DefaultValue1")), rowNumber)
                        If arrAddOn.Length > 1 Then If Trim(arrAddOn(1)) <> "" Then strInnerHtml &= "&nbsp;" & Trim(arrAddOn(1))
                    End If
                Case "RD"
                    strValue = "SetRadioValue(GetValueIndexObj(" & Chr(34) & "hdObjRd" & strSpecialFieldPrefix & "" & Chr(34) & ",##), " _
                        & "GetValueObj(" & Chr(34) & "hdObjVal" & Trim(drRow.Item("ContentID")) & "" & Chr(34) & "), " & rowNumber & ")"
                    strInnerHtml &= BuildHTMLRadio(drRow.Item("AddOnValue"), "hdObjRd" & strSpecialFieldPrefix, drRow.Item("DefaultValue"), strValue, intCount)
                    If intCount < 2 Then Return ""
                Case "MS"
                    strValue = "OpenHelpJS(" & Chr(34) & Trim(drRow.Item("AddOnValue")) & Chr(34) & ", " _
                        & Chr(34) & "hdObjVal" & Trim(drRow.Item("ContentID")) & "" & Chr(34) & ", " _
                        & Chr(34) & "hdObjVal1" & Trim(drRow.Item("ContentID")) & "" & Chr(34) & ", " _
                        & rowNumber & ", " & Chr(34) & Chr(34) & ")"
                    strInnerHtml &= BuildHTMLTextField("hdObjVal1" & Trim(drRow.Item("ContentID")) & "", Trim(drRow.Item("DefaultValue1")), rowNumber, True)
                    strInnerHtml &= "</td>"
                    strInnerHtml &= "<td nowrap width='1%' valign='middle' align='left' class='BorderTop questext'>"
                    strInnerHtml &= "<img style='cursor: pointer' onclick='" & strValue & "' alt='Select...' " _
                        & " src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/file.gif' />"

                Case "DT"
                    strInnerHtml &= BuildHTMLDateFieldC1Calender("hdObjDate" & strSpecialFieldPrefix & "0", "hdObjVal" & Trim(drRow.Item("ContentID")) & "", drRow.Item("DefaultValue"), rowNumber)

                Case "DTP"
                    strInnerHtml &= "<table cellspacing='0' cellpadding='0' border='0'><tr>"
                    strInnerHtml &= "<td nowrap width='1%'>"
                    strInnerHtml &= BuildHTMLDateFieldC1Calender("hdObjDate" & strSpecialFieldPrefix & "0", "hdObjVal" & Trim(drRow.Item("ContentID")) & "", drRow.Item("DefaultValue"), rowNumber)
                    strInnerHtml &= "</td>"
                    strInnerHtml &= "<td nowrap width='1%'>"
                    strInnerHtml &= "&nbsp;&nbsp;&nbsp;&nbsp;to&nbsp;&nbsp;"
                    strInnerHtml &= "</td>"
                    strInnerHtml &= "<td nowrap width='1%'>"
                    strInnerHtml &= BuildHTMLDateFieldC1Calender("hdObjDate" & strSpecialFieldPrefix & "1", "hdObjVal1" & Trim(drRow.Item("ContentID")) & "", drRow.Item("DefaultValue1"), rowNumber)
                    strInnerHtml &= "</td>"
                    strInnerHtml &= "<td nowrap width='97%'>&nbsp;</td>"
                    strInnerHtml &= "</tr></table>"

                Case Else
                    Return ""
            End Select
            strInnerHtml &= "</td>"
            ' ------------------------------------------------------------

            ' --- Put Column 2 -------------------------------------------
            If InStr("__CBOT__CBOD__CBOP__", "_" & Trim(drRow.Item("objType")) & "_") > 0 Then
                strInnerHtml &= "<td nowrap width='50%' colspan='2' valign='middle' align='left' class='BorderTop BorderRight questext'>"
                Select Case Trim(drRow.Item("objType"))
                    Case "CBOT"
                        strInnerHtml &= BuildHTMLTextField("hdObjVal2" & Trim(drRow.Item("ContentID")) & "", Trim(drRow.Item("DefaultValue2")), rowNumber)
                    Case "CBOD"
                        strInnerHtml &= BuildHTMLDateFieldC1Calender("hdObjDate" & strSpecialFieldPrefix & "0", "hdObjVal2" & Trim(drRow.Item("ContentID")) & "", drRow.Item("DefaultValue2"), rowNumber)

                    Case "CBOP"
                        strInnerHtml &= "<table cellspacing='0' cellpadding='0' border='0'><tr>"
                        strInnerHtml &= "<td nowrap width='1%'>"
                        strInnerHtml &= BuildHTMLDateFieldC1Calender("hdObjDate" & strSpecialFieldPrefix & "0", "hdObjVal2" & Trim(drRow.Item("ContentID")) & "", drRow.Item("DefaultValue2"), rowNumber)
                        strInnerHtml &= "</td>"
                        strInnerHtml &= "<td nowrap width='1%'>"
                        strInnerHtml &= "&nbsp;&nbsp;&nbsp;&nbsp;to&nbsp;&nbsp;"
                        strInnerHtml &= "</td>"
                        strInnerHtml &= "<td nowrap width='1%'>"
                        strInnerHtml &= BuildHTMLDateFieldC1Calender("hdObjDate" & strSpecialFieldPrefix & "1", "hdObjVal3" & Trim(drRow.Item("ContentID")) & "", drRow.Item("DefaultValue3"), rowNumber)
                        strInnerHtml &= "</td>"
                        strInnerHtml &= "<td nowrap width='97%'>&nbsp;</td>"
                        strInnerHtml &= "</tr></table>"

                    Case Else
                        strInnerHtml &= "&nbsp;"
                End Select

                strInnerHtml &= "</td>"
            End If
            ' ------------------------------------------------------------
            strInnerHtml &= "</tr>"
            Return strInnerHtml
        End Function
#End Region

#Region " Format Objects "
        Public Function BuildHTMLDateFieldC1Calender(ByVal strDateFieldName As String, ByVal strDateHiddenName As String, ByVal strDateValue As String, ByVal RowIdx As Integer) As String
            Dim dtValue As Object
            dtValue = CommonFxn.DateCheck.GetStringToDate(strDateValue, intDtFormat)

            strDateValue = IIf(IsDBNull(dtValue), "", CommonFxn.DateCheck.DateToString(dtValue, 0))

            Return GetC1DateTextHTML(strDateFieldName, strDateHiddenName, strDateValue, , , , RowIdx, False)

        End Function
        Public Function BuildHTMLTextField(ByVal strTextFieldName As String, ByVal strTextValue As String, ByVal RowIdx As Integer, Optional ByVal IsReadOnly As Boolean = False) As String
            Dim strHTMLTextField As String
            strHTMLTextField = "<input type='text' name='" & strTextFieldName & "' id='" & strTextFieldName & "' " _
                    & " " & IIf(IsReadOnly, " readOnly ", "") & " " _
                    & " value='" & Trim(Replace(strTextValue, "'", "&#39;")) & "' maxLength='50' " _
                    & " class='" & IIf(IsReadOnly, "InputNoBorder", "InputBorder") & " questext' style='width:100%' />"
            Return strHTMLTextField
        End Function
        Public Function BuildHTMLNumericTextField(ByVal strTextFieldName As String, ByVal strTextValue As String, ByVal RowIdx As Integer, Optional ByVal IsReadOnly As Boolean = False) As String
            Dim strHTMLTextField As String
            strHTMLTextField = "<input type='text' name='" & strTextFieldName & "' id='" & strTextFieldName & "' " _
                    & " " & IIf(IsReadOnly, " readOnly ", " onblur='checkNumeric(this,0)' ") & " " _
                    & " value='" & IIf(Val(strTextValue) > 0, Val(strTextValue), "") & "' maxLength='50' " _
                    & " class='" & IIf(IsReadOnly, "InputNoBorder", "InputBorder") & " questext' style='width:80px; text-align:right' />"
            Return strHTMLTextField
        End Function
        Public Function BuildHTMLRadio(ByVal strRadioString As String, ByVal strRadioName As String, ByVal strSelectedValue As String, ByVal strRadioOnSelect As String, ByRef intRadioCount As Integer) As String
            Dim iCbo As Integer
            Dim strHTMLRadio, arrRdVal(), arrValCnt(), strLRadioOnSelect As String

            strHTMLRadio = ""
            If Trim(strRadioString) = "" Then Return "&nbsp;"

            arrRdVal = Split(strRadioString, "|")
            For iCbo = 0 To arrRdVal.Length - 1
                arrValCnt = Split(arrRdVal(iCbo), "~")
                strLRadioOnSelect = Replace(strRadioOnSelect, "##", Format(iCbo, "0"))
                strHTMLRadio &= "<input type='radio' name='" & strRadioName & "' id='" & strRadioName & "' " _
                    & " " & IIf(Trim(arrValCnt(1)) = Trim(strSelectedValue), " checked ", "") & " " _
                    & " value='" & arrValCnt(1) & "' onclick='" & strLRadioOnSelect & "' />" _
                 & "&nbsp;<a class='questext' href='javascript:" & strLRadioOnSelect & "'>" & arrValCnt(0) & "</a>&nbsp;&nbsp;&nbsp;&nbsp;"
            Next
            intRadioCount = arrRdVal.Length
            Return strHTMLRadio
        End Function
        Public Function BuildHTMLCombo(ByVal strComboString As String, ByVal strComboName As String, ByVal strSelectedValue As String, ByVal strComboOnChange As String, ByRef intComboCount As Integer, Optional ByVal Editable As Boolean = True, Optional ByVal strWidth As String = "100%", Optional ByVal strStyle As String = "", Optional ByVal strClass As String = "", Optional ByVal iIDColumn As Int16 = 1) As String
            Dim iCbo As Integer
            Dim strHTMLCombo, arrCboVal(), arrValCnt() As String

            strHTMLCombo = ""
            If Trim(strComboString) = "" Then Return "&nbsp;"
            If Trim(strClass) = "" Then strClass = "InputNoBorder questext2 XXSmall"

            arrCboVal = Split(strComboString, "|")
            strHTMLCombo &= "<select name='" & strComboName & "' id='" & strComboName & "' " _
                & " class='" & strClass & "' style='width:" & strWidth & ";" & strStyle & "' " _
                & " " & IIf(Editable, "", " disabled ") & " " _
                & " " & IIf(Editable And Trim(strComboOnChange) <> "", "onchange='" & Trim(strComboOnChange) & "'", "") & " >"

            For iCbo = 0 To arrCboVal.Length - 1
                arrValCnt = Split(arrCboVal(iCbo), "~")
                If arrValCnt.Length < 2 Then ReDim Preserve arrValCnt(1)
                strHTMLCombo &= "<option " & IIf(Trim(arrValCnt(iIDColumn)) = strSelectedValue, " selected ", " ") & " value='" & Trim(arrValCnt(iIDColumn)) & "'>" _
                    & arrValCnt(IIf(iIDColumn = 0, 1, 0)) & "</option>"
            Next
            strHTMLCombo &= "</select>"

            intComboCount = arrCboVal.Length
            Return strHTMLCombo
        End Function
        Public Function BuildHTMLCombo(ByVal dtCombo As DataTable, ByVal strComboName As String, ByVal strSelectedValue As String, ByVal strComboOnChange As String, ByRef intComboCount As Integer, Optional ByVal Editable As Boolean = True, Optional ByVal strWidth As String = "100%", Optional ByVal strStyle As String = "", Optional ByVal strClass As String = "", Optional ByVal iIdIndx As Integer = 1, Optional ByVal strHeight As String = "100%") As String
            Dim iCbo As Integer
            Dim strHTMLCombo, strID, strDs As String
            If IsNothing(dtCombo) OrElse dtCombo.Columns.Count < 2 Then Return "&nbsp;"

            If Trim(strClass) = "" Then strClass = "InputNoBorder questext2 XXSmall"
            strHTMLCombo = "<select name='" & strComboName & "' id='" & strComboName & "' " _
                & " class='" & strClass & "' style='width:" & strWidth & ";height:" & strHeight & ";" & strStyle & "' " _
                & " " & IIf(Editable, "", " disabled ") & " " _
                & " " & IIf(Editable And Trim(strComboOnChange) <> "", "onchange='" & Trim(strComboOnChange) & "'", "") & " >"

            For iCbo = 0 To dtCombo.Rows.Count - 1
                strID = Trim(dtCombo.Rows(iCbo).Item(iIdIndx))
                strDs = Trim(dtCombo.Rows(iCbo).Item(IIf(iIdIndx = 1, 0, 1)))
                strHTMLCombo &= "<option " & IIf(strID = Trim(strSelectedValue), " selected ", " ") & " value='" & strID & "'>" _
                    & strDs & "</option>"
            Next
            strHTMLCombo &= "</select>"

            intComboCount = dtCombo.Rows.Count
            Return strHTMLCombo
        End Function
        Public Function BuildHTMLCheckboxList(ByVal dt0 As DataTable, ByVal sCheckboxID As String, ByVal strComboOnChange As String, Optional ByVal Editable As Boolean = True, Optional ByVal Orientation As Boolean = True) As String
            Dim iChk As Integer
            Dim strHTML As String

            strHTML = "<table name='tbl" & sCheckboxID & "' id='tbl" & sCheckboxID & "' cellpadding='1' cellspacing='0' border='0' class='InputNoBorder questext2 ' style='width:100%'>"
            If Orientation Then strHTML &= "<tr>"
            For iChk = 0 To dt0.Rows.Count - 1
                If Not Orientation Then strHTML &= "<tr>"

                strHTML &= "<td nowrap width='1%' align='right' valign='middle' class='questext2'>"
                strHTML &= "<input type='checkbox' id='chk" & sCheckboxID & "_" & iChk & "' name='chk" & sCheckboxID & "_" & iChk & "' class='chk" & sCheckboxID & "' " _
                    & " value='" & Trim(dt0.Rows(iChk).Item(0)) & "' " & IIf(Editable, "", " disabled ") & " />&nbsp;"
                strHTML &= "</td>"

                strHTML &= "<td width='1%' align='left' valign='middle' class='questext2'>"
                If Editable Then strHTML &= "<a class='questext' href='javascript:SetCheckBoxByID(" & Chr(34) & "chk" & sCheckboxID & "_" & iChk & "" & Chr(34) & ")'>"
                strHTML &= "" & Trim(dt0.Rows(iChk).Item(1)) & "</a>&nbsp;"
                strHTML &= "</td>"

                If Not Orientation Then strHTML &= "</tr>"
            Next
            If Orientation Then strHTML &= "</tr>"
            strHTML &= "</table>"
            strHTML &= "<input type='hidden' id='hd" & sCheckboxID & "Length' name='hd" & sCheckboxID & "Length' value='" & dt0.Rows.Count & "' />"

            Return strHTML
        End Function
        Public Function BuildHTMLRadioList(ByVal strRadioList As String, ByVal sRdlName As String, ByVal sSelectedID As String, Optional ByVal Editable As Boolean = True, Optional ByVal sClass As String = "", Optional ByVal sOnChange As String = "", Optional ByVal Orientation As Boolean = True) As String
            Dim iRD As Integer
            Dim strHTML, strVal, aItemList(), aElement() As String

            If Trim(sOnChange) = "" Then sOnChange = "javascript:SetRadioLabelByID('rd" + sRdlName + "','hd" + sRdlName + "','##VALUE##')"

            aItemList = Split(strRadioList, "|")

            strHTML = "<table name='tbl" & sRdlName & "' id='tbl" & sRdlName & "' cellpadding='1' cellspacing='0' border='0' class='questext2 " & sClass & "' style='width:100%;background-Color: transparent;'>"
            If Orientation Then strHTML &= "<tr>"
            For iRD = 0 To aItemList.Length - 1
                aElement = Split(aItemList(iRD), "~")
                If aElement.Length < 2 Or Trim(aElement(0)) = "" Or Trim(aElement(1)) = "" Then Continue For

                If Not Orientation Then strHTML &= "<tr>"

                strVal = Replace(sOnChange, "##VALUE##", "" & Trim(aElement(1)) & "")
                strHTML &= "<td nowrap width='1%' align='right' valign='middle'>"
                strHTML &= "<input type='radio' id='rd" & sRdlName & "_" & Trim(aElement(1)) & "' name='rd" & sRdlName & "' " _
                        & " value='" & Trim(aElement(1)) & "' " & IIf(Trim(aElement(1)) = sSelectedID, " checked ", "") & " " _
                        & " onclick=" & strVal & " " & IIf(Editable, "", " disabled ") & " />"
                strHTML &= "</td>"
                strHTML &= "<td nowrap align='left' valign='middle'>"
                strHTML &= "<a class='questext' id='anc" & sRdlName & "_" & Trim(aElement(1)) & "' name='anc" & sRdlName & "' " _
                        & " href=" & strVal & " " & IIf(Editable, "", " disabled ") & " >" & Trim(aElement(0)) & "</a>&nbsp;"
                strHTML &= "</td>"

                If Not Orientation Then strHTML &= "</tr>"
            Next
            If Orientation Then strHTML &= "</tr>"
            strHTML &= "</table>"
            strHTML &= "<input type='hidden' id='hd" & sRdlName & "' name='hd" & sRdlName & "' value='" & sSelectedID & "' />"

            Return strHTML
        End Function

        Public Function BuildConfigHTMLCombo(ByVal strComboString As String, ByVal strComboName As String, ByVal intSelectedValue As Integer, ByVal strComboOnChange As String, Optional ByVal Editable As Boolean = True, Optional ByVal strWidth As String = "100%") As String
            Dim iCbo As Integer
            Dim strHTMLCombo, arrCboVal(), arrValCnt() As String

            strHTMLCombo = ""
            If Trim(strComboString) = "" Then Return "&nbsp;"

            arrCboVal = Split(strComboString, "|")
            strHTMLCombo &= "<select name='" & strComboName & "' id='" & strComboName & "' " _
                & " class='InputNoBorder questext XXSmall " & IIf(intSelectedValue > 0, "Bold", "") & "' style='width:" & strWidth & "' " _
                & " " & IIf(Editable, "", " disabled ") & " " _
                & " " & IIf(Editable And Trim(strComboOnChange) <> "", "onchange='" & Trim(strComboOnChange) & "'", "") & " >"
            For iCbo = 0 To arrCboVal.Length - 1
                arrValCnt = Split(arrCboVal(iCbo), "~")
                strHTMLCombo &= "<option " & IIf(Val(arrValCnt(0)) = intSelectedValue, " selected ", " ") & " value='" & arrValCnt(0) & "'>" _
                    & arrValCnt(1) & "</option>"
            Next
            strHTMLCombo &= "</select>"
            Return strHTMLCombo
        End Function
#End Region

#Region " Build Base Query "
        Private Function BuildBaseQuery(ByVal strBaseQueryType As String) As String
            Select Case strBaseQueryType
                Case "SR"       ' Sample Request
                    BuildBaseQuery = BuildBaseQuerySR()
                Case "CPO"      ' Customer Purchase Order
                    BuildBaseQuery = BuildBaseQueryPO("Convert(int, POHdr.POType) < 50")
                Case "VPO"      ' Vendor Purchase Order
                    BuildBaseQuery = BuildBaseQueryPO("Convert(int, POHdr.POType) > 50")
                Case "INV"      ' Shipping Invoice 
                    BuildBaseQuery = BuildBaseQueryINV()
                Case Else
                    BuildBaseQuery = ""
            End Select
        End Function
        Private Function BuildBaseQuerySR() As String
            Dim strBaseQry As String
            ' --- Build Base Query ---------------------------------------
            strBaseQry = " Select DISTINCT SR.CompanyID, SR.CustomerID, SR.CustDeptID, SR.VendorID, SR.TeamID, SR.MRTeam, SR.SeasonID, SR.SampleTypeID, "
            If CommonFxn.User.ContactType = 1 Then          ' Customer
                strBaseQry &= " (Case ISNULL(SR.CustomerID,'') When '" & CommonFxn.User.ContactID & "' Then '05' Else '-1' End) As TeamMode "
            ElseIf CommonFxn.User.ContactType = 2 Then      ' Vendor
                strBaseQry &= " (Case ISNULL(SR.VendorID,'') When '" & CommonFxn.User.ContactID & "' Then '05' Else '-1' End) As TeamMode "
            ElseIf CommonFxn.User.ContactType = 3 Then      ' Liasion Agency
                strBaseQry &= " "
            Else                                            'Employee
                strBaseQry &= " ISNULL((Select Min(Case UserTeams.UserType When '05' Then '00' Else UserTeams.UserType End) From UserTeams " & _
                "           Where (UserTeams.UserType = '05' " & _
                "               Or UserTeams.SubTeamID in (SR.TeamID, SR.MRTeam, ISNULL(SR.QRID, ''), ISNULL(SR.QPAID,''), ISNULL(SR.LRID, '')) ) " & _
                "           And UserTeams.UserID = '" & CommonFxn.User.ID & "'),'-1') As TeamMode "
            End If
            strBaseQry &= " From SampleRqstHdr SR  " & _
                " Where 1=1 "

            If CommonFxn.User.ContactType = 1 Then          ' Customer
                strBaseQry &= " And SR.CustomerID = '" & Trim(CommonFxn.User.ContactID) & "' "
                If Trim(CommonFxn.User.AssoContactID) <> "" Then strBaseQry &= " And SR.CustBuyerID = '" & Trim(CommonFxn.User.AssoContactID) & "' "
            ElseIf CommonFxn.User.ContactType = 2 Then      ' Vendor
                strBaseQry &= " And SR.VendorID = '" & CommonFxn.User.ContactID & "' "
                If Trim(CommonFxn.User.AssoContactID) <> "" Then strBaseQry &= " And SR.VenMerchID = '" & Trim(CommonFxn.User.AssoContactID) & "' "
            End If
            ' ------------------------------------------------------------

            Return strBaseQry
        End Function
        Private Function BuildBaseQueryPO(Optional ByVal strWhere As String = "") As String
            Dim strBaseQry As String
            Dim POFxn As POClass

            POFxn = New POClass(CommonFxn)

            ' --- Build Base Query ---------------------------------------
            strBaseQry = " Select DISTINCT POHdr.CompanyID, POHdr.CustomerID, POHdr.DeptID, POHdr.VendorID, " & _
                " POHdr.TeamID, POHdr.MRTeam, POHdr.SeasonID, POHdr.POLevelID, "
            strBaseQry &= " " & POFxn.GetUserInPOTeamCount("0,1,5,12") & " As TeamMode "
            strBaseQry &= " From POHdr Where 1=1 "

            strBaseQry &= " And " & POFxn.GetUserInPOTeamCount() & " > 0 "
            If Trim(strWhere) <> "" Then strBaseQry &= " And " & strWhere
            ' ------------------------------------------------------------
            Return strBaseQry
        End Function
        Private Function BuildBaseQueryINV() As String
            Dim strBaseQry As String
            Dim POFxn As POClass

            POFxn = New POClass(CommonFxn)

            ' --- Build Base Query ---------------------------------------
            strBaseQry = " Select Distinct InvHdr.CompanyID, InvHdr.CustomerID, InvHdr.VendorID, InvHdr.Portofloading, " & _
                " InvHdr.Portofdischarge,  InvHdr.paymentid, InvHdr.Shipvia,  InvHdr.POLogID " & _
                "  from Invoicehdr InvHdr Where 1=1 "

            'strBaseQry &= " And " & POFxn.GetUserInPOTeamCount() & " > 0 "
            ' ------------------------------------------------------------
            Return strBaseQry
        End Function

#End Region

#Region " Save Selection Criteria "
        Public Function SaveSelectionCriteriaSetting(ByVal strSCFormID As String, ByVal strSCContentID As String, ByVal strToSave As String) As Boolean
            Dim int0Save As Integer
            Dim strSvQry, arrRows(), arrVal() As String


            ' --- Split Vales to Save ------------------------------------
            arrRows = strToSave.Split("|")
            If IsNothing(arrRows) Then Return True
            ' ------------------------------------------------------------

            ' == Save Data ============================================================================================
            For int0Save = 0 To arrRows.Length - 1
                arrVal = Split(arrRows(int0Save), "~")
                If arrVal.Length < 6 Then ReDim Preserve arrVal(5)
                If Val(arrVal(0)) > 0 Then

                    ' --- Parse Date Value ---------------------------------------
                    If InStr("__DT__DTP__", "_" & Trim(arrVal(1)) & "_") > 0 Then
                        arrVal(2) = CommonFxn.DateCheck.ConvertDateFormat(arrVal(2), 0, intDtFormat)
                    End If
                    If InStr("__DTP__", "_" & Trim(arrVal(1)) & "_") > 0 Then
                        arrVal(3) = CommonFxn.DateCheck.ConvertDateFormat(arrVal(3), 0, intDtFormat)
                    End If
                    If InStr("__CBOD__CBOP__", "_" & Trim(arrVal(1)) & "_") > 0 Then
                        arrVal(4) = CommonFxn.DateCheck.ConvertDateFormat(arrVal(4), 0, intDtFormat)
                    End If
                    If InStr("__CBOP__", "_" & Trim(arrVal(1)) & "_") > 0 Then
                        arrVal(5) = CommonFxn.DateCheck.ConvertDateFormat(arrVal(5), 0, intDtFormat)
                    End If
                    ' ------------------------------------------------------------

                    ' --- Check if Record Exists ---------------------------------
                    strSvQry = RetrieveInfo("userFormConfigDetail", "FormID = '" & Trim(strSCFormID) & "' And ContentID = '" & Trim(strSCContentID) & "' " & _
                        "       And ObjID = " & Val(arrVal(0)) & " And UserID = '" & Trim(CommonFxn.User.ID) & "'", "UserID")
                    If Trim(strSvQry) = "" Then    ' Insert
                        strSvQry = "insert into UserFormConfigDetail ( UserID, FormID, ContentID, ObjID, " & _
                            " DefaultValue, DefaultValue1, DefaultValue2, DefaultValue3, SeqNo, ShowNoShow ) " & _
                            " values( '" & Trim(CommonFxn.User.ID) & "', '" & Trim(strSCFormID) & "', " & _
                            " '" & Trim(strSCContentID) & "', " & Val(arrVal(0)) & ", " & _
                            " '" & Replace(Trim(arrVal(2)), "'", "''") & "', " & _
                            " '" & Replace(Trim(arrVal(3)), "'", "''") & "', " & _
                            " '" & Replace(Trim(arrVal(4)), "'", "''") & "', " & _
                            " '" & Replace(Trim(arrVal(5)), "'", "''") & "', " & _
                            " " & int0Save & ", 1) "
                        If CommonFxn.ExecuteQuery(strSvQry) < 0 Then Return False
                    Else                                                            ' Update
                        strSvQry = "Update UserFormConfigDetail set " & _
                            " DefaultValue = '" & Replace(Trim(arrVal(2)), "'", "''") & "', " & _
                            " DefaultValue1 = '" & Replace(Trim(arrVal(3)), "'", "''") & "', " & _
                            " DefaultValue2 = '" & Replace(Trim(arrVal(4)), "'", "''") & "', " & _
                            " DefaultValue3 = '" & Replace(Trim(arrVal(5)), "'", "''") & "', " & _
                            " SeqNo = " & int0Save & ", ShowNoShow = 1 " & _
                            " Where FormID = '" & Trim(strSCFormID) & "' And ContentID = '" & Trim(strSCContentID) & "' " & _
                            "       And ObjID = " & Val(arrVal(0)) & " And UserID = '" & Trim(CommonFxn.User.ID) & "' "
                        If CommonFxn.ExecuteQuery(strSvQry) < 0 Then Return False
                    End If
                    ' ------------------------------------------------------------
                End If
            Next
            ' =========================================================================================================
            Return True
        End Function
        Public Function ResetQuickAccessSelectionSetting(ByVal strSCFormID As String, ByVal strSCContentID As String) As Boolean
            Dim strSvQry As String

            ' == Reset Data ===========================================================================================
            strSvQry = "Update UserFormConfigDetail set " & _
                " UserFormConfigDetail.DefaultValue = sysFormConfigDetail.DefaultValue, " & _
                " UserFormConfigDetail.DefaultValue1 = sysFormConfigDetail.DefaultValue1, " & _
                " UserFormConfigDetail.DefaultValue2 = sysFormConfigDetail.DefaultValue2, " & _
                " UserFormConfigDetail.DefaultValue3 = sysFormConfigDetail.DefaultValue3 " & _
                " From UserFormConfigDetail " & _
                " Inner Join sysFormConfigDetail on sysFormConfigDetail.FormID = UserFormConfigDetail.FormID " & _
                "                   And sysFormConfigDetail.ContentID = UserFormConfigDetail.ContentID " & _
                "                   And sysFormConfigDetail.ObjID = UserFormConfigDetail.ObjID " & _
                "                   And UserFormConfigDetail.UserID = '" & Trim(CommonFxn.User.ID) & "' " & _
                " Where UserFormConfigDetail.FormID = '" & Trim(strSCFormID) & "' " & _
                "           And UserFormConfigDetail.ContentID = '" & Trim(strSCContentID) & "' "
            If CommonFxn.ExecuteQuery(strSvQry) < 0 Then Return False
            ' =========================================================================================================
            Return True
        End Function
#End Region

#Region " Save In Master(s) "
        Public Function SaveGenDetailsV1(ByVal strGenID As String, ByVal strGenDescr As String, ByVal strMainDescr As String, ByRef strpGenRowID As String, Optional ByVal strGenOptID As String = "301085") As Boolean
            Dim strMapQry, strMainID As String
            Dim dsMap0 As DataSet

            ' --- If User has rights ----------------------------------------------
            If Not CommonFxn.GetOption(Mid(strGenOptID, 1, 6) & "001", strGenID & "|") Then Return False
            ' ---------------------------------------------------------------------

            ' -- Server side validations ------------------------------------------
            ' Not Blank
            If Trim(strMainDescr) = "" Then
                MessageString = strGenDescr & " cannot be blank!"
                Return False
            End If

            ' Unique
            strMapQry = " Select pGenRowID From GenMst " & _
                " Where GenID = '" & strGenID & "' " & _
                " And MainDescr = '" & Replace(Trim(strMainDescr), "'", "''") & "' "
            dsMap0 = CommonFxn.GetData(strMapQry)

            If dsMap0.Tables(0).Rows.Count > 0 Then
                strpGenRowID = dsMap0.Tables(0).Rows(0).Item("pGenRowID")
                Return True
            End If
            ' ---------------------------------------------------------------------

            ' --- Connect to Database ---------------------------------------------
            If CommonFxn.ExecuteQuery("Begin Tran") < 0 Then
                MessageString = "Could not connect to database, please Contact Administrator !"
                Return False
            End If
            ' ---------------------------------------------------------------------

            ' --- Generate IDs ----------------------------------------------------
            strMapQry = "Select ISNULL(Max(pGenrowID),0) as pGenRowID From GenMst where LOCID = '" & CommonFxn.ApplicationValues.Item("Location") & "'"
            dsMap0 = CommonFxn.GetData(strMapQry)
            strpGenRowID = CommonFxn.ApplicationValues.Item("Location") & Format(Val(Mid(dsMap0.Tables(0).Rows(0).Item("pGenRowID"), 4)) + 1, "0000000")

            strMapQry = "Select ISNULL(Max(MainID),0) as MainID from GenMst where GenID = '" & strGenID & "' and LOCID = '" & CommonFxn.ApplicationValues.Item("Location") & "' "
            dsMap0 = CommonFxn.GetData(strMapQry)
            strMainID = CommonFxn.ApplicationValues.Item("Location") & Format(Val(Mid(dsMap0.Tables(0).Rows(0).Item("MainID"), 4)) + 1, "0000000")
            ' ---------------------------------------------------------------------

            ' --- Inser GenMst -----------------------------------------------------
            strMapQry = " Insert Into GenMst(pGenRowID, LocID, GenID, MainID, SubID, " & _
                  " Abbrv, MainDescr, recEnable, recDirty, recUser ) " & _
                  " Values ( '" & strpGenRowID & "', " & _
                  " '" & CommonFxn.ApplicationValues.Item("Location") & "', '" & strGenID & "', " & _
                  " '" & strMainID & "', '', " & _
                  " '" & Replace(Trim(strMainDescr), "'", "''") & "', '" & Replace(Trim(strMainDescr), "'", "''") & "', " & _
                  " 1, 1, '" & CommonFxn.User.ID & "' )"
            If CommonFxn.ExecuteQuery(strMapQry) < 0 Then
                CommonFxn.ExecuteQuery("Rollback Tran")
                MessageString = "Could not insert the record in General Master Table"
                Return False
            End If
            ' ---------------------------------------------------------------------
            CommonFxn.ExecuteQuery("Commit Tran")

            Return True
        End Function
        Public Function SaveGenMst(ByVal strGenID As String, ByVal arrParam As String(), ByRef strpRowID As String, Optional ByVal strOptID As String = "301085") As String
            Dim strMapQry As String
            Dim dsMap0 As DataSet

            '' arrParam(0) => MainDescr
            '' arrParam(1) => Abbrv
            '' arrParam(2) => chrVal1
            strpRowID = ""
            ' --- If User has rights ----------------------------------------------
            If Not CommonFxn.GetOption(Mid(strOptID, 1, 6) & "001", strGenID & "|") Then Return False
            ' ---------------------------------------------------------------------

            If arrParam.Length < 3 Then ReDim Preserve arrParam(2)
            ' -- Server side validations ------------------------------------------
            ' Not Blank
            If Trim(strGenID) = "" Or Trim(arrParam(0)) = "" Then Return "Cannot insert master with blank Name"

            ' Unique
            strMapQry = " Select pGenRowID From GenMst " & _
                " Where GenID = '" & strGenID & "' " & _
                " And ( dbo.GetFuzzyDescr(MainDescr) = dbo.GetFuzzyDescr('" & Replace(Trim(arrParam(0)), "'", "''") & "') ) "
            dsMap0 = CommonFxn.GetData(strMapQry)

            If dsMap0.Tables(0).Rows.Count > 0 Then Return "Name is already defined"
            ' ---------------------------------------------------------------------

            ' --- Connect to Database ---------------------------------------------
            If CommonFxn.ExecuteQuery("Begin Tran") < 0 Then Return "Could not connect to database, please Contact Administrator !"

            ' --- Generate IDs ----------------------------------------------------    
            strpRowID = CommonFxn.GenerateNewID("GenMst", "pGenRowID")
            ' ---------------- ----------------------------------------------------

            strMapQry = " INSERT INTO GenMst(pGenRowID, LocID, GenID, MainID, SubID, MainDescr, Abbrv,  " & _
               " chrVal1, NumVal2, NumVal3, recEnable, recDirty, recUser ) " & _
               " Values ( '" & strpRowID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', '" & strGenID & "', '', '', " & _
               " '" & Replace(Trim(arrParam(0)), "'", "''") & "', '" & Replace(Trim(arrParam(1)), "'", "''") & "', " & _
               " '" & Replace(Trim(arrParam(2)), "'", "''") & "', " & _
               " " & IIf(strGenID = "035", " 1, 1, ", " 0, 0, ") & " 1, 1, '" & CommonFxn.User.ID & "' ) "
            If CommonFxn.ExecuteQuery(strMapQry) < 0 Then
                CommonFxn.ExecuteQuery("Rollback Tran")
                Return "Could not insert the record in Master Table"
            End If
            ' ---------------------------------------------------------------------
            CommonFxn.ExecuteQuery("Commit Tran")

            Return ""
        End Function
        Public Function SaveGenSizeGroupMst(ByVal strGenID As String, ByVal strGenRowID As String, ByVal arrParam As String(), ByRef strpRowID As String, Optional ByVal strOptID As String = "301085") As String
            Dim strMapQry As String
            Dim dsMap0 As DataSet

            '' arrParam(0) => Size
            strpRowID = ""
            ' --- If User has rights ----------------------------------------------
            If Not CommonFxn.GetOption(Mid(strOptID, 1, 6) & "001", strGenID & "|") Then Return False
            ' ---------------------------------------------------------------------

            If arrParam.Length < 1 Then ReDim Preserve arrParam(0)
            ' -- Server side validations ------------------------------------------
            ' Not Blank
            If Trim(strGenRowID) = "" Or Trim(arrParam(0)) = "" Then Return "Cannot insert master with blank Size"

            ' Unique
            strMapQry = " Select pRowID From GenSizeGroupMst " & _
                " Where GenRowID = '" & strGenRowID & "' " & _
                " And ( dbo.GetFuzzyDescr(SizeGroupDescr) = dbo.GetFuzzyDescr('" & Replace(Trim(arrParam(0)), "'", "''") & "') ) "
            dsMap0 = CommonFxn.GetData(strMapQry)

            If dsMap0.Tables(0).Rows.Count > 0 Then Return "Size is already defined"
            ' ---------------------------------------------------------------------

            ' --- Connect to Database ---------------------------------------------
            If CommonFxn.ExecuteQuery("Begin Tran") < 0 Then Return "Could not connect to database, please Contact Administrator !"

            ' --- Generate IDs ----------------------------------------------------    
            strpRowID = CommonFxn.GenerateNewID("GenSizeGroupMst")
            ' ---------------- ----------------------------------------------------

            strMapQry = " INSERT INTO GenSizeGroupMst(pRowID, LocID, GenRowID, SizeGroupDescr, recEnable, recDirty, recUser ) " & _
                " Values ( '" & strpRowID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', '" & strGenRowID & "', " & _
                " '" & Replace(Trim(arrParam(0)), "'", "''") & "', 1, 1, '" & CommonFxn.User.ID & "' ) "
            If CommonFxn.ExecuteQuery(strMapQry) < 0 Then
                CommonFxn.ExecuteQuery("Rollback Tran")
                Return "Could not insert the record in Size Table"
            End If
            ' ---------------------------------------------------------------------
            CommonFxn.ExecuteQuery("Commit Tran")

            Return ""
        End Function
        Public Function SaveAssoHeader(ByVal strAssoTypeID As String, ByVal arrParam As String(), ByRef strpRowID As String, Optional ByVal strOptID As String = "301052000") As String
            Dim strMapQry As String
            Dim dsMap0 As DataSet

            '' arrParam(0) => Name & Display Name
            '' arrParam(1) => Abbrv
            '' arrParam(2) => Email
            strpRowID = ""
            ' --- If User has rights ----------------------------------------------
            If Not CommonFxn.GetOption(Mid(strOptID, 1, 6) & "001") Then Return "You do not have access to add Master"
            ' ---------------------------------------------------------------------

            If arrParam.Length < 3 Then ReDim Preserve arrParam(2)
            ' -- Server side validations ------------------------------------------
            ' Not Blank
            If Trim(strAssoTypeID) = "" Or Trim(arrParam(0)) = "" Then Return "Cannot insert master with blank Name"

            ' Unique
            strMapQry = " Select pRowID From AssoHeader " & _
                " Where AssociateTypeID = '" & strAssoTypeID & "' " & _
                " And ( dbo.GetFuzzyDescr(DisplayName) = dbo.GetFuzzyDescr('" & Replace(Trim(arrParam(0)), "'", "''") & "') " & _
                "       Or dbo.GetFuzzyDescr(Name) = dbo.GetFuzzyDescr('" & Replace(Trim(arrParam(0)), "'", "''") & "' ) )"
            dsMap0 = CommonFxn.GetData(strMapQry)

            If dsMap0.Tables(0).Rows.Count > 0 Then Return "Name is already defined"
            ' ---------------------------------------------------------------------

            ' --- Connect to Database ---------------------------------------------
            If CommonFxn.ExecuteQuery("Begin Tran") < 0 Then Return "Could not connect to database, please Contact Administrator !"

            ' --- Generate IDs ----------------------------------------------------    
            strpRowID = CommonFxn.GenerateNewID("AssoHeader")
            ' ---------------- ----------------------------------------------------

            strMapQry = " INSERT INTO AssoHeader(pRowID, LocID, AssociateTypeID, AssoType, DisplayName, Name, Abbrv, Email, " & _
                " recEnable, recDirty, recUser ) " & _
                " Values ( '" & strpRowID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', '" & strAssoTypeID & "', " & _
                " '" & strAssoTypeID & "', '" & Replace(Trim(arrParam(0)), "'", "''") & "', '" & Replace(Trim(arrParam(0)), "'", "''") & "', " & _
                " '" & Replace(Trim(arrParam(1)), "'", "''") & "', '" & Replace(Trim(arrParam(2)), "'", "''") & "', " & _
                " 1, 1, '" & CommonFxn.User.ID & "' ) "
            If CommonFxn.ExecuteQuery(strMapQry) < 0 Then
                CommonFxn.ExecuteQuery("Rollback Tran")
                Return "Could not insert the record in AssoHeader Table"
            End If
            ' ---------------------------------------------------------------------
            CommonFxn.ExecuteQuery("Commit Tran")

            Return ""
        End Function
        Public Function SaveAssoContact(ByVal strAssoTypeID As String, ByVal strAssoID As String, ByVal arrParam As String(), ByRef strpRowID As String, Optional ByVal strContType As String = "21", Optional ByVal strOptID As String = "301052000") As String
            Dim strMapQry As String
            Dim dsMap0 As DataSet

            '' arrParam(0) => Name & Display Name
            '' arrParam(1) => Abbrv (chrVal1)
            '' arrParam(2) => Email
            strpRowID = ""
            ' --- If User has rights ----------------------------------------------
            If Not CommonFxn.GetOption(Mid(strOptID, 1, 6) & "001") Then Return "You do not have access to add Master"
            ' ---------------------------------------------------------------------

            If arrParam.Length < 3 Then ReDim Preserve arrParam(2)
            ' -- Server side validations ------------------------------------------
            ' Not Blank
            If Trim(strAssoTypeID) = "" Or Trim(strAssoID) = "" Or Trim(arrParam(0)) = "" Then Return "Cannot insert master with blank Name"

            ' Unique
            strMapQry = " Select pRowID From AssoContact " & _
                " Where AssoType = '" & strAssoTypeID & "' AND AssoID = '" & strAssoID & "'" & _
                " And ( dbo.GetFuzzyDescr(DisplayName) = dbo.GetFuzzyDescr('" & Replace(Trim(arrParam(0)), "'", "''") & "') " & _
                "       Or dbo.GetFuzzyDescr(Name) = dbo.GetFuzzyDescr('" & Replace(Trim(arrParam(0)), "'", "''") & "' ) )"
            dsMap0 = CommonFxn.GetData(strMapQry)

            If dsMap0.Tables(0).Rows.Count > 0 Then Return "Name is already defined"
            ' ---------------------------------------------------------------------

            ' --- Connect to Database ---------------------------------------------
            If CommonFxn.ExecuteQuery("Begin Tran") < 0 Then Return "Could not connect to database, please Contact Administrator !"

            ' --- Generate IDs ----------------------------------------------------    
            strpRowID = CommonFxn.GenerateNewID("AssoContact")
            ' ---------------- ----------------------------------------------------

            strMapQry = " INSERT INTO AssoContact(pRowID, LocID, AssoID, AssoType, AssoMainID, ContType, DisplayName, Name, chrVal1, Email, Fax, " & _
                " recEnable, recDirty, recUser ) " & _
                " Values ( '" & strpRowID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                " '" & strAssoID & "', '" & strAssoTypeID & "', '" & strAssoTypeID & "', '" & strContType & "', " & _
                " '" & Replace(Trim(arrParam(0)), "'", "''") & "', '" & Replace(Trim(arrParam(0)), "'", "''") & "', " & _
                " '" & Replace(Trim(arrParam(1)), "'", "''") & "', '" & Replace(Trim(arrParam(2)), "'", "''") & "', '', " & _
                " 1, 1, '" & CommonFxn.User.ID & "' ) "
            If CommonFxn.ExecuteQuery(strMapQry) < 0 Then
                CommonFxn.ExecuteQuery("Rollback Tran")
                Return "Could not insert the record in Asso Contact Table"
            End If
            ' ---------------------------------------------------------------------
            CommonFxn.ExecuteQuery("Commit Tran")

            Return ""
        End Function
        Public Function SaveMaterialMst(ByVal strItemType As String, ByVal strCategoryID As String, ByVal arrParam As String(), ByRef strpRowID As String, Optional ByVal strOptID As String = "301052000") As String
            Dim strMapQry, strItemNo As String
            Dim dsMap0 As DataSet

            '' arrParam(0) => Level 1
            '' arrParam(1) => Level 2
            '' arrParam(2) => Level 3
            strpRowID = ""
            ' --- If User has rights ----------------------------------------------
            If Not CommonFxn.GetOption(Mid(strOptID, 1, 6) & "001") Then Return "You do not have access to add Master"
            ' ---------------------------------------------------------------------

            If arrParam.Length < 3 Then ReDim Preserve arrParam(2)
            ' -- Server side validations ------------------------------------------
            ' Not Blank
            If Trim(strItemType) = "" Or Trim(strCategoryID) = "" Or Trim(arrParam(0)) = "" Then Return "Cannot insert master with blank Name"

            ' Unique
            strMapQry = " Select pRowID From MaterialMst " & _
                " Where CategoryID = '" & strCategoryID & "' " & _
                " And ( dbo.GetFuzzyDescr(Level1) = dbo.GetFuzzyDescr('" & Replace(Trim(arrParam(0)), "'", "''") & "') )"
            dsMap0 = CommonFxn.GetData(strMapQry)

            If dsMap0.Tables(0).Rows.Count > 0 Then Return "Material is already defined"
            ' ---------------------------------------------------------------------

            ' --- Connect to Database ---------------------------------------------
            If CommonFxn.ExecuteQuery("Begin Tran") < 0 Then Return "Could not connect to database, please Contact Administrator !"

            ' --- Generate IDs ----------------------------------------------------    
            strpRowID = CommonFxn.GenerateNewID("MaterialMst")
            strItemNo = CommonFxn.GenerateNewCode("MaterialMst", "ItemNo", "BM")
            ' ---------------- ----------------------------------------------------

            strMapQry = " INSERT INTO MaterialMst(pRowID, LocID, ItemTypeID, CategoryID, ItemNo, Level1, Level2, Level3, " & _
                " recEnable, recDirty, recUser ) " & _
                " Values ( '" & strpRowID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', '" & strItemType & "', '" & strCategoryID & "', " & _
                " '" & Replace(Trim(strItemNo), "'", "''") & "', " & _
                " " & IIf(Trim(arrParam(0)) = "", "NULL", "'" & Replace(Trim(arrParam(0)), "'", "''") & "'") & ", " & _
                " " & IIf(Trim(arrParam(1)) = "", "NULL", "'" & Replace(Trim(arrParam(1)), "'", "''") & "'") & ", " & _
                " " & IIf(Trim(arrParam(2)) = "", "NULL", "'" & Replace(Trim(arrParam(2)), "'", "''") & "'") & ", " & _
                " 1, 1, '" & CommonFxn.User.ID & "' ) "
            If CommonFxn.ExecuteQuery(strMapQry) < 0 Then
                CommonFxn.ExecuteQuery("Rollback Tran")
                Return "Could not insert the record in Material Table"
            End If
            ' ---------------------------------------------------------------------
            CommonFxn.ExecuteQuery("Commit Tran")

            Return ""
        End Function
#End Region
#End Region

#Region " Data Formatting Functions "
        Public Function DelayDaysToColorConfig(ByVal intDays As Integer, ByVal strColorConfig As String) As String
            If Trim(strColorConfig) = "" Then Return ""

            Dim iLoop As Integer
            Dim arrDaysSlab(), arrColorCode(), strColorCode As String

            arrDaysSlab = Split(strColorConfig, "|") '' 2~FFFF66|5~FF9900|10~FF0000
            strColorCode = ""
            For iLoop = 0 To arrDaysSlab.Length - 1
                arrColorCode = Split(arrDaysSlab(iLoop), "~")

                If Val(arrColorCode(0)) >= intDays Then Return strColorCode

                If arrColorCode.Length > 1 Then If Trim(arrColorCode(1)) <> "" Then strColorCode = "#" & Trim(arrColorCode(1))
            Next
            Return strColorCode
        End Function
        Public Function FetchCompleteAddress(ByVal AssoType As String, ByVal AssoID As String, ByRef AssoName As String, Optional ByVal IncludePhoneFax As Boolean = False, Optional ByVal strAssoAddrID As String = "", Optional ByVal IncludeEmail As Boolean = False, Optional ByVal IncludeWebURL As Boolean = False) As String
            Dim strQry, strAssoAddress As String
            Dim ds00 As DataSet
            strQry = " Select AssoName = (Case ISNULL(gdAsso.Name,'') When '' Then ISNULL(gdAsso.DisplayName,'') Else ISNULL(gdAsso.Name,'') End), " & _
                " ISNULL(gdAssoAddr.Address,'') As AssoAddress, ISNULL(gdAssoAddr.City,'') As AssoCity, " & _
                " ISNULL(gdAssoAddr.Zip,'') As AssoZip, ISNULL(gdAssoAddr.State,'') As AssoState, " & _
                " ISNULL(gdAssoAddr.CountryID,'') As AssoCountryID, ISNULL(gdAssoAddrCountry.MainDescr,'') As AssoCountryDescr, " & _
                " ISNULL(gdAssoAddr.CountryCode,'') As AssoCountryCode, ISNULL(gdAssoAddr.CityCode,'') As AssoCityCode, " & _
                " ISNULL(gdAssoAddr.PhoneNo1,'') As AssoPhoneNo1, ISNULL(gdAssoAddr.PhoneNo2,'') As AssoPhoneNo2, ISNULL(gdAssoAddr.PhoneNo3,'') As AssoPhoneNo3, " & _
                " ISNULL(gdAssoAddr.Fax,'') As AssoFax, ISNULL(gdAssoAddr.Email,'') As AssoEmail, ISNULL(gdAssoAddr.WebURL,'') As AssoWebURL " & _
                " From AssoHeader gdAsso on gdAsso.pRowID = InvH.AssoID  " & _
                " Left Join AssoAddress gdAssoAddr on gdAssoAddr.AssoID = gdAsso.pRowID " & _
                "               And " & IIf(Trim(strAssoAddrID) = "", "gdAssoAddr.AddrType = '01'", " gdAssoAddr.pRowID='" & Trim(strAssoAddrID) & "'") & " " & _
                " Left Join GenMst gdAssoAddrCountry on gdAssoAddrCountry.pGenRowID = gdAssoAddr.CountryID "
            ds00 = CommonFxn.GetData(strQry)

            AssoName = "" : strAssoAddress = ""
            If ds00.Tables(0).Rows.Count > 0 Then
                AssoName = Trim(ds00.Tables(0).Rows(0).Item("AssoName"))
                strAssoAddress = BuildAddress(ds00.Tables(0).Rows(0), "Asso", True)
            End If
            Return strAssoAddress
        End Function
        Public Function BuildAddress(ByVal drAddr As DataRow, ByVal strFieldPrefix As String, Optional ByVal IncludePhoneFax As Boolean = False, Optional ByVal IncludeEmail As Boolean = False, Optional ByVal IncludeWebURL As Boolean = False, Optional ByVal IncludeLineBreak As Boolean = True, Optional ByVal PhoneInNewLine As Boolean = True, Optional ByVal CountryInNewLine As Boolean = True, Optional ByVal IncludeState As Boolean = True) As String
            Dim strValue, strValue2, strLineBreak As String

            strLineBreak = IIf(IncludeLineBreak, Chr(13), ", ")
            ' Address
            strValue = Trim(drAddr.Item(strFieldPrefix & "Address"))

            ' City & Zip
            strValue2 = Trim(drAddr.Item(strFieldPrefix & "City"))
            strValue2 &= IIf(strValue2 <> "" And Trim(drAddr.Item(strFieldPrefix & "Zip")) <> "", " - ", "")
            strValue2 &= Trim(drAddr.Item(strFieldPrefix & "Zip"))
            If strValue <> "" And strValue2 <> "" Then strValue &= strLineBreak
            If strValue2 <> "" Then strValue &= strValue2

            ' State & Country
            If IncludeState Then
                strValue2 = Trim(drAddr.Item(strFieldPrefix & "State"))
                strValue2 &= IIf(strValue2 <> "" And Trim(drAddr.Item(strFieldPrefix & "CountryDescr")) <> "", " - ", "")
            Else : strValue2 = ""
            End If

            strValue2 &= Trim(drAddr.Item(strFieldPrefix & "CountryDescr"))
            If strValue <> "" And strValue2 <> "" AndAlso CountryInNewLine Then strValue &= strLineBreak
            If strValue2 <> "" Then strValue &= strValue2

            If Not IncludeLineBreak Then strLineBreak = IIf(PhoneInNewLine, Chr(13), ", ")

            If IncludePhoneFax Then
                ' Phone
                strValue2 = ""
                If Trim(drAddr.Item(strFieldPrefix & "CountryCode")) <> "" Then
                    strValue2 &= Trim(drAddr.Item(strFieldPrefix & "CountryCode"))
                    If Trim(drAddr.Item(strFieldPrefix & "PhoneNo1")) <> "" Or Trim(drAddr.Item(strFieldPrefix & "PhoneNo2")) <> "" Or Trim(drAddr.Item(strFieldPrefix & "PhoneNo3")) <> "" Or Trim(drAddr.Item(strFieldPrefix & "CityCode")) <> "" Then strValue2 &= "-"
                End If
                If Trim(drAddr.Item(strFieldPrefix & "CityCode")) <> "" Then
                    strValue2 &= Trim(drAddr.Item(strFieldPrefix & "CityCode"))
                    If Trim(drAddr.Item(strFieldPrefix & "PhoneNo1")) <> "" Or Trim(drAddr.Item(strFieldPrefix & "PhoneNo2")) <> "" Or Trim(drAddr.Item(strFieldPrefix & "PhoneNo3")) <> "" Then strValue2 &= "-"
                End If
                strValue2 &= Trim(drAddr.Item(strFieldPrefix & "PhoneNo1"))
                strValue2 &= IIf(Trim(drAddr.Item(strFieldPrefix & "PhoneNo1")) <> "" And Trim(drAddr.Item(strFieldPrefix & "PhoneNo2")) <> "", " / ", "")
                strValue2 &= Trim(drAddr.Item(strFieldPrefix & "PhoneNo2"))
                strValue2 &= IIf(Trim(drAddr.Item(strFieldPrefix & "PhoneNo2")) <> "" And Trim(drAddr.Item(strFieldPrefix & "PhoneNo3")) <> "", " / ", "")
                strValue2 &= Trim(drAddr.Item(strFieldPrefix & "PhoneNo3"))

                If strValue <> "" And strValue2 <> "" Then strValue &= strLineBreak
                If strValue2 <> "" Then strValue &= "Phone: " & strValue2

                ' Fax
                strValue2 = Trim(drAddr.Item(strFieldPrefix & "Fax"))
                If strValue <> "" And strValue2 <> "" Then strValue &= strLineBreak
                If strValue2 <> "" Then strValue &= "Fax: " & strValue2
            End If

            If IncludeEmail Then     ' Email
                strValue2 = Trim(drAddr.Item(strFieldPrefix & "Email"))
                If strValue <> "" And strValue2 <> "" Then strValue &= strLineBreak
                If strValue2 <> "" Then strValue &= "Email: " & strValue2
            End If

            If IncludeWebURL Then     ' Web URL
                strValue2 = Trim(drAddr.Item(strFieldPrefix & "WebURL"))
                If strValue <> "" And strValue2 <> "" Then strValue &= strLineBreak
                If strValue2 <> "" Then strValue &= "Web: " & strValue2
            End If

            Return strValue
        End Function


        Public Function BuildAddressEXPO(ByVal drAddr As DataRow, ByVal strFieldPrefix As String, Optional ByVal IncludePhoneFax As Boolean = False, Optional ByVal IncludeEmail As Boolean = False, Optional ByVal IncludeWebURL As Boolean = False, Optional ByVal IncludeLineBreak As Boolean = True, Optional ByVal PhoneInNewLine As Boolean = True, Optional ByVal CountryInNewLine As Boolean = True, Optional ByVal IncludeState As Boolean = True) As String
            Dim strValue, strValue2, strLineBreak As String

            strLineBreak = IIf(IncludeLineBreak, Chr(13), ", ")
            ' Address
            strValue = Trim(drAddr.Item(strFieldPrefix & "Address"))

            ' City & Zip
            'strValue2 = Trim(drAddr.Item(strFieldPrefix & "City"))
            'strValue2 &= IIf(strValue2 <> "" And Trim(drAddr.Item(strFieldPrefix & "Zip")) <> "", " - ", "")
            'strValue2 &= Trim(drAddr.Item(strFieldPrefix & "Zip"))
            'If strValue <> "" And strValue2 <> "" Then strValue &= strLineBreak
            'If strValue2 <> "" Then strValue &= strValue2

            ' Fax
            strValue2 = Trim(drAddr.Item(strFieldPrefix & "Fax"))
            If strValue <> "" And strValue2 <> "" Then strValue &= strLineBreak
            If strValue2 <> "" Then strValue &= "GSTIN/UIN: " & strValue2

            ' State & Country
            If IncludeState Then
                strValue2 = "State Name: " + Trim(drAddr.Item(strFieldPrefix & "State"))
                'strValue2 &= IIf(strValue2 <> "" And Trim(drAddr.Item(strFieldPrefix & "CountryDescr")) <> "", " - ", "")
            Else : strValue2 = ""
            End If

            'strValue2 &= Trim(drAddr.Item(strFieldPrefix & "CountryDescr"))
            If strValue <> "" And strValue2 <> "" AndAlso CountryInNewLine Then strValue &= strLineBreak
            If strValue2 <> "" Then strValue &= strValue2

            If Not IncludeLineBreak Then strLineBreak = IIf(PhoneInNewLine, Chr(13), ", ")

            If IncludePhoneFax Then
                ' Phone
                strValue2 = ""
                If Trim(drAddr.Item(strFieldPrefix & "CountryCode")) <> "" Then
                    strValue2 &= Trim(drAddr.Item(strFieldPrefix & "CountryCode"))
                    If Trim(drAddr.Item(strFieldPrefix & "PhoneNo1")) <> "" Or Trim(drAddr.Item(strFieldPrefix & "PhoneNo2")) <> "" Or Trim(drAddr.Item(strFieldPrefix & "PhoneNo3")) <> "" Or Trim(drAddr.Item(strFieldPrefix & "CityCode")) <> "" Then strValue2 &= "-"
                End If
                If Trim(drAddr.Item(strFieldPrefix & "CityCode")) <> "" Then
                    strValue2 &= Trim(drAddr.Item(strFieldPrefix & "CityCode"))
                    If Trim(drAddr.Item(strFieldPrefix & "PhoneNo1")) <> "" Or Trim(drAddr.Item(strFieldPrefix & "PhoneNo2")) <> "" Or Trim(drAddr.Item(strFieldPrefix & "PhoneNo3")) <> "" Then strValue2 &= "-"
                End If
                strValue2 &= Trim(drAddr.Item(strFieldPrefix & "PhoneNo1"))
                strValue2 &= IIf(Trim(drAddr.Item(strFieldPrefix & "PhoneNo1")) <> "" And Trim(drAddr.Item(strFieldPrefix & "PhoneNo2")) <> "", " / ", "")
                strValue2 &= Trim(drAddr.Item(strFieldPrefix & "PhoneNo2"))
                strValue2 &= IIf(Trim(drAddr.Item(strFieldPrefix & "PhoneNo2")) <> "" And Trim(drAddr.Item(strFieldPrefix & "PhoneNo3")) <> "", " / ", "")
                strValue2 &= Trim(drAddr.Item(strFieldPrefix & "PhoneNo3"))

                If strValue <> "" And strValue2 <> "" Then strValue &= strLineBreak
                If strValue2 <> "" Then strValue &= "Phone: " & strValue2


            End If

            If IncludeEmail Then     ' Email
                strValue2 = Trim(drAddr.Item(strFieldPrefix & "Email"))
                If strValue <> "" And strValue2 <> "" Then strValue &= strLineBreak
                If strValue2 <> "" Then strValue &= "Email: " & strValue2
            End If

            If IncludeWebURL Then     ' Web URL
                strValue2 = Trim(drAddr.Item(strFieldPrefix & "WebURL"))
                If strValue <> "" And strValue2 <> "" Then strValue &= strLineBreak
                If strValue2 <> "" Then strValue &= "Web: " & strValue2
            End If

            Return strValue
        End Function
        Public Function BuildAddressWithOutBreak(ByVal drAddr As DataRow, ByVal strFieldPrefix As String, Optional ByVal IncludePhoneFax As Boolean = False, Optional ByVal IncludeEmail As Boolean = False, Optional ByVal IncludeWebURL As Boolean = False, Optional ByVal IncludeLineBreak As Boolean = True, Optional ByVal PhoneInNewLine As Boolean = True) As String
            Dim strValue, strValue2, strLineBreak As String

            strLineBreak = IIf(IncludeLineBreak, Chr(13), ", ")
            ' Address
            strValue = Trim(drAddr.Item(strFieldPrefix & "Address"))

            ' City & Zip
            strValue2 = Trim(drAddr.Item(strFieldPrefix & "City"))
            strValue2 &= IIf(strValue2 <> "" And Trim(drAddr.Item(strFieldPrefix & "Zip")) <> "", " - ", "")
            strValue2 &= Trim(drAddr.Item(strFieldPrefix & "Zip"))
            If strValue <> "" And strValue2 <> "" Then strValue &= ", "
            If strValue2 <> "" Then strValue &= strValue2

            ' State & Country
            strValue2 = Trim(drAddr.Item(strFieldPrefix & "State"))
            strValue2 &= IIf(strValue2 <> "" And Trim(drAddr.Item(strFieldPrefix & "CountryDescr")) <> "", " - ", "")
            strValue2 &= Trim(drAddr.Item(strFieldPrefix & "CountryDescr"))
            If strValue <> "" And strValue2 <> "" Then strValue &= strLineBreak
            If strValue2 <> "" Then strValue &= strValue2

            If Not IncludeLineBreak Then strLineBreak = IIf(PhoneInNewLine, Chr(13), ", ")

            If IncludePhoneFax Then
                ' Phone
                strValue2 = ""
                If Trim(drAddr.Item(strFieldPrefix & "CountryCode")) <> "" Then
                    strValue2 &= Trim(drAddr.Item(strFieldPrefix & "CountryCode"))
                    If Trim(drAddr.Item(strFieldPrefix & "PhoneNo1")) <> "" Or Trim(drAddr.Item(strFieldPrefix & "PhoneNo2")) <> "" Or Trim(drAddr.Item(strFieldPrefix & "PhoneNo3")) <> "" Or Trim(drAddr.Item(strFieldPrefix & "CityCode")) <> "" Then strValue2 &= "-"
                End If
                If Trim(drAddr.Item(strFieldPrefix & "CityCode")) <> "" Then
                    strValue2 &= Trim(drAddr.Item(strFieldPrefix & "CityCode"))
                    If Trim(drAddr.Item(strFieldPrefix & "PhoneNo1")) <> "" Or Trim(drAddr.Item(strFieldPrefix & "PhoneNo2")) <> "" Or Trim(drAddr.Item(strFieldPrefix & "PhoneNo3")) <> "" Then strValue2 &= "-"
                End If
                strValue2 &= Trim(drAddr.Item(strFieldPrefix & "PhoneNo1"))
                strValue2 &= IIf(Trim(drAddr.Item(strFieldPrefix & "PhoneNo1")) <> "" And Trim(drAddr.Item(strFieldPrefix & "PhoneNo2")) <> "", " / ", "")
                strValue2 &= Trim(drAddr.Item(strFieldPrefix & "PhoneNo2"))
                strValue2 &= IIf(Trim(drAddr.Item(strFieldPrefix & "PhoneNo2")) <> "" And Trim(drAddr.Item(strFieldPrefix & "PhoneNo3")) <> "", " / ", "")
                strValue2 &= Trim(drAddr.Item(strFieldPrefix & "PhoneNo3"))

                If strValue <> "" And strValue2 <> "" Then strValue &= strLineBreak
                If strValue2 <> "" Then strValue &= "Phone: " & strValue2

                ' Fax
                strValue2 = Trim(drAddr.Item(strFieldPrefix & "Fax"))
                If strValue <> "" And strValue2 <> "" Then strValue &= ", "
                If strValue2 <> "" Then strValue &= "Fax: " & strValue2
            End If

            If IncludeEmail Then     ' Email
                strValue2 = Trim(drAddr.Item(strFieldPrefix & "Email"))
                If strValue <> "" And strValue2 <> "" Then strValue &= strLineBreak
                If strValue2 <> "" Then strValue &= "Email: " & strValue2
            End If

            If IncludeWebURL Then     ' Web URL
                strValue2 = Trim(drAddr.Item(strFieldPrefix & "WebURL"))
                If strValue <> "" And strValue2 <> "" Then strValue &= strLineBreak
                If strValue2 <> "" Then strValue &= "Web: " & strValue2
            End If

            Return Replace(strValue, vbCrLf, ", ")
        End Function
#End Region

#Region " Misc Code "
        Public Function removeZeros(ByVal Key As String, Optional ByVal PrefixLength As Integer = 2) As String
            If Trim(Key) = "" OrElse Trim(Key).Length <> 10 Then Return Key
            removeZeros = Left(Key, PrefixLength) & Val(Mid(Key, PrefixLength + 1))
        End Function
        Public Function GetNthString(ByVal intNumber As Integer) As String
            GetNthString = Format(intNumber, "0")
            If intNumber = 1 Then
                GetNthString &= "st"
            ElseIf intNumber = 2 Then
                GetNthString &= "nd"
            ElseIf intNumber = 3 Then
                GetNthString &= "rd"
            Else
                GetNthString &= "th"
            End If
        End Function
        Public Function ConvertInt2String(ByVal intNumber As Integer) As String
            Dim strVal1 As String
            Dim intDec, intUnit As Integer

            strVal1 = Trim(Format(intNumber, "0"))
            intDec = Val(Right(strVal1, 2))
            intUnit = Val(Right(strVal1, 1))

            If intDec = 11 Or intDec = 12 Or intDec = 13 Or intUnit < 1 Or intUnit > 3 Then
                strVal1 &= "th"
            ElseIf intUnit = 1 Then
                strVal1 &= "st"
            ElseIf intUnit = 2 Then
                strVal1 &= "nd"
            ElseIf intUnit = 3 Then
                strVal1 &= "rd"
            End If
            Return strVal1
        End Function
        Public Function PadZeros(ByVal Key As String, Optional ByVal PrefixLength As Integer = 2, Optional ByVal DesiredLength As Integer = 10) As String
            PadZeros = Left(Key, PrefixLength) & Right(Replace(Space(DesiredLength), " ", "0") & Mid(Key, PrefixLength + 1), DesiredLength - PrefixLength)
        End Function
        Public Function ReplaceAllErrChars(ByVal strToTrans As String) As String
            strToTrans = Replace(Replace(strToTrans, Chr(251), """"), Chr(241), "&")
            ReplaceAllErrChars = strToTrans
        End Function
        Function roundfloat(ByVal dblValue As Double, ByVal intDecimal As Integer) As Double
            Dim divideBy As Integer
            divideBy = 1
            Dim RVal As Double
            RVal = dblValue
            Dim i As Integer
            For i = 0 To intDecimal - 1
                RVal = RVal * 10
                divideBy = divideBy * 10
            Next
            RVal = Int(RVal)
            roundfloat = RVal / divideBy
        End Function
        Public Function GetCharSequence(ByVal intSeqNo As Integer, Optional ByVal LowerCase As Boolean = False) As String
            Dim ibtBaseNo As Integer
            ibtBaseNo = Asc(IIf(LowerCase, "a", "A")) - 1

            If intSeqNo <= 26 Then Return Chr(intSeqNo + ibtBaseNo)

            Dim intMod, intRem As Integer
            intMod = System.Math.DivRem(intSeqNo, 26, intRem)
            If intRem < 1 Then
                Return Chr(intMod + ibtBaseNo - 1) & Chr(26 + ibtBaseNo)
            Else
                Return Chr(intMod + ibtBaseNo) & Chr(intRem + ibtBaseNo)
            End If
        End Function
        Public Function BuildArrayToString(ByVal arrSome() As String, Optional ByVal strChar As String = "|") As String
            Dim intA2SLoop As Integer
            Dim strString As String
            strString = ""
            For intA2SLoop = 0 To arrSome.Length - 1
                strString &= Trim(arrSome(intA2SLoop)) & strChar
            Next
            Return strString
        End Function
#End Region

#Region " Home Page Navigation "

#Region "Modular View Layout"
        ' Header Layout in Modular View------------------------------By Deepak
        Public Sub GetHeaderSelection(ByVal sPageType As String, ByVal blnHome As Boolean, ByVal strAJAXObjName As String, Optional ByVal blnTopLeftMenu As Boolean = True, Optional ByVal blnTopRightMenu As Boolean = True, Optional ByVal blnTime As Boolean = True, Optional ByVal sPageKeyID As String = "")
            Dim dtLinks As DataTable : Dim ds As DataSet
            Dim strValue, strValue1, strWidth, strHeight, arrInfo(), strURL, strLinkID As String
            HttpContext.Current.Response.Write("<tr>")
            HttpContext.Current.Response.Write("<td colspan='3' align='right' valign='bottom'>")
            HttpContext.Current.Response.Write("<table width='100%' border='0' cellpadding='0' cellspacing='0' class='LogoHdrTbl'>")
            HttpContext.Current.Response.Write("<tr>")

            'Customer Logo Header
            HttpContext.Current.Response.Write("<td width='7%' rowspan='2' align='left' style='padding-left:1%' valign='bottom'>")
            strValue = "" : strValue1 = "" : strWidth = "148" : strHeight = "42"
            dtLinks = GetNavConfigData("01", "02")
            If dtLinks.Rows.Count > 0 Then
                If dtLinks.Rows(0).Item("IsURLChanged") > 0 Then
                    strValue1 = "javascript:LoadLink(91," & Chr(34) & dtLinks.Rows(0).Item("URLDescr") & Chr(34) & ")"
                Else
                    strLinkID = Trim(dtLinks.Rows(0).Item("URLDescr"))
                    strValue1 = "javascript:LoadLink(" & Val(strLinkID) & "," & Chr(34) & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & Chr(34) & ")"
                End If
                'strValue1 = "javascript:LoadLink(100," & Chr(34) & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & Chr(34) & ")"
                arrInfo = dtLinks.Rows(0).Item("AddOnInfo").Split("|")
                Try
                    strValue = arrInfo(0).Split("~")(2)
                    strWidth = arrInfo(1).Split("~")(2)
                    strHeight = arrInfo(2).Split("~")(2)
                Catch ex As Exception
                End Try
                If Trim(strValue) <> "" And UCase(Trim(strValue.Split(".")(0))) = "HOMEIMG" & "02" Then
                    strValue = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationOutput) _
                        & "" & Trim(strValue)
                Else
                    strValue = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationPath) _
                        & "sysImages\HomeImages\" & Trim(strValue)
                End If
            End If

            If Trim(strValue) <> "" Then
                strValue = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & _
                    "/ImageThumb/frmThumbNail.aspx?ImageName=" & Replace(strValue, "/", "!~|") & _
                    "&Width=" & strWidth & "&Height=" & strHeight & ""
                HttpContext.Current.Response.Write("<img style='cursor: pointer; margin-bottom:-2px' " & IIf(Trim(strValue1) <> "", " onclick='" & Replace(strValue1, "'", "&#39;") & "' ", "") & " src='" & strValue & "' hspace='0' vspace='0'>")
            End If


            HttpContext.Current.Response.Write("</td>")
            'Customer Logo Header

            'Get Time Zone
            If blnTime Then GetTimeZoneDetails(strAJAXObjName, blnView:=True)
            'Get Time Zone

            'Buyer Ease Logo
            HttpContext.Current.Response.Write("<td width='1%' align='right' valign='bottom'>")
            strValue = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationPath) _
                        & "sysImages/BuyerEaseLogo.png"
            HttpContext.Current.Response.Write("<img style='cursor: pointer; margin-bottom:-2px'  src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/BuyerEaseLogo.png' hspace='0' vspace='0' height='58px' width='236px' >")
            HttpContext.Current.Response.Write("</td>")
            'Buyer Ease Logo

            HttpContext.Current.Response.Write("</tr>")
            HttpContext.Current.Response.Write("</table>")
            HttpContext.Current.Response.Write("</td>")
            HttpContext.Current.Response.Write("</tr>")


            'Header Menu
            HttpContext.Current.Response.Write("<tr>")
            HttpContext.Current.Response.Write("<td colspan='3' align='left' valign='middle' class='HeaderMenu'><div class='Topmenu'><ul>")
            ' -- Format Right Top Header Navigation Start-----------------------------------------------

            Dim intLoop As Integer



            If CommonFxn.User.LoggedIn Then

                'BuyerEase Express User Login Left Menu Start

                If blnHome Then             ' Home
                    HttpContext.Current.Response.Write("<li><a href='javascript:LoadLink(" & IIf(CommonFxn.User.LoggedIn, 16, 17) & "," & Chr(34) & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & Chr(34) & ", 0)'>Home</a></li>")
                End If

                If blnTopLeftMenu Then
                    If CommonFxn.GetOption("301093000") Then
                        HttpContext.Current.Response.Write("<li><a href='javascript:LoadLink(" & 151 & "," & Chr(34) & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & Chr(34) & ", 0)'>Task Calendar</a></li>")
                    End If

                    dtLinks = GetNavConfigData("02")
                    For intLoop = 0 To dtLinks.Rows.Count - 1

                        If dtLinks.Rows(0).Item("IsURLChanged") > 0 Then
                            strValue1 = "javascript:LoadLink(91," & Chr(34) & dtLinks.Rows(intLoop).Item("URLDescr") & Chr(34) & ")"
                        Else
                            strLinkID = Trim(dtLinks.Rows(intLoop).Item("URLDescr"))
                            strValue1 = "javascript:LoadLink(" & Val(strLinkID) & "," & Chr(34) & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & Chr(34) & "," & Chr(34) & "1" & Chr(34) & ")"
                        End If

                        strValue = "<li><a href='" & Replace(strValue1, "'", "&#39;") & "' " _
                            & " >" & Replace(Trim(dtLinks.Rows(intLoop).Item("CaptionName")), "'", "&#39;") & "</a></li>"
                        HttpContext.Current.Response.Write(strValue)
                    Next


                    'HttpContext.Current.Response.Write("<li><a href='javascript:LoadLink(76)' >Contact Us</a></li>")

                    'strURL = "javascript:ShowModulerDashBoard(405," & Chr(34) & "System Configuration" & Chr(34) & ", 1," & Chr(34) & "" & Chr(34) & ")"
                    'HttpContext.Current.Response.Write("<li><a href='" & strURL & "' >Setting</a></li>")

                End If
                'BuyerEase Express User Login Left Menu End

            ElseIf CommonFxn.Buyer.LoggedIn Then

                'Buyer Login Left Menu Start
                '-----------------VIN55--- is use for if user come form mail--------
                If sPageKeyID <> "55" Then
                    dtLinks = GetNavConfigData("02", "36")
                    If dtLinks.Rows.Count > 0 Then


                        If dtLinks.Rows(0).Item("IsURLChanged") > 0 Then
                            strValue1 = "javascript:LoadLink(91," & Chr(34) & dtLinks.Rows(0).Item("URLDescr") & Chr(34) & ")"
                        Else
                            strLinkID = Trim(dtLinks.Rows(0).Item("URLDescr"))
                            strValue1 = "javascript:LoadLink(" & Val(strLinkID) & "," & Chr(34) & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & Chr(34) & "," & Chr(34) & "0" & Chr(34) & ")"
                        End If

                        strValue = "<li><a href='" & Replace(strValue1, "'", "&#39;") & "' " _
                            & " >" & Replace(Trim(dtLinks.Rows(0).Item("CaptionName")), "'", "&#39;") & "</a></li>"
                        HttpContext.Current.Response.Write(strValue)
                        'HttpContext.Current.Response.Write("<li><a href='javascript:LoadLink(101," & Chr(34) & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & Chr(34) & ")' >Catalog</a></li>")
                    End If
                End If
                'Buyer Login Left Menu End
            Else
                'WithOut Any Login Left Menu
                If sPageKeyID <> "55" And sPageKeyID <> "VIN55" Then
                    dtLinks = GetNavConfigData("02", "36")
                    If dtLinks.Rows.Count > 0 Then


                        If dtLinks.Rows(0).Item("IsURLChanged") > 0 Then
                            strValue1 = "javascript:LoadLink(91," & Chr(34) & dtLinks.Rows(0).Item("URLDescr") & Chr(34) & ")"
                        Else
                            strLinkID = Trim(dtLinks.Rows(0).Item("URLDescr"))
                            strValue1 = "javascript:LoadLink(" & Val(strLinkID) & "," & Chr(34) & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & Chr(34) & "," & Chr(34) & "0" & Chr(34) & ")"
                        End If

                        strValue = "<li><a href='" & Replace(strValue1, "'", "&#39;") & "' " _
                            & " >" & Replace(Trim(dtLinks.Rows(0).Item("CaptionName")), "'", "&#39;") & "</a></li>"
                        HttpContext.Current.Response.Write(strValue)
                        'HttpContext.Current.Response.Write("<li><a href='javascript:LoadLink(101," & Chr(34) & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & Chr(34) & ")' >Catalog</a></li>")
                    End If
                End If

                If sPageType.ToUpper = "LOGINPAGE" Then
                    If dtLinks.Rows.Count > 0 Then
                        dtLinks = GetNavConfigData("02", "38")
                        If dtLinks.Rows(0).Item("IsURLChanged") > 0 Then
                            strValue1 = "javascript:LoadLink(91," & Chr(34) & dtLinks.Rows(0).Item("URLDescr") & Chr(34) & ")"
                        Else
                            strLinkID = Trim(dtLinks.Rows(0).Item("URLDescr"))
                            strValue1 = "javascript:LoadLink(" & Val(strLinkID) & "," & Chr(34) & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & Chr(34) & "," & Chr(34) & "0" & Chr(34) & ")"
                        End If

                        strValue = "<li><a href='" & Replace(strValue1, "'", "&#39;") & "' " _
                            & " >" & Replace(Trim(dtLinks.Rows(0).Item("CaptionName")), "'", "&#39;") & "</a></li>"
                        HttpContext.Current.Response.Write(strValue)
                        'HttpContext.Current.Response.Write("<li><a href='javascript:LoadLink(111," & Chr(34) & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & Chr(34) & ")' >Contact Us</a></li>")
                    End If
                End If
                'WithOut Any Login Left Menu

            End If

            HttpContext.Current.Response.Write("</ul></div>")


            HttpContext.Current.Response.Write("<div class='TopLoginDtl'>")
            HttpContext.Current.Response.Write("<table><tr>")

            If CommonFxn.User.LoggedIn Then

                If blnTopRightMenu Then
                    strValue = "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/user.Png"
                    ds = CommonFxn.GetData("Select Isnull(AttachmentName,'') As ImageName from UserMaster Where pUserID='" & Trim(CommonFxn.User.ID) & "'")
                    If Not ds Is Nothing Then
                        If ds.Tables(0).Rows.Count > 0 Then

                            If Trim(ds.Tables(0).Rows(0).Item("ImageName")) <> "" Then
                                strValue1 = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationOutput) & "UserProfile\" & Trim(ds.Tables(0).Rows(0).Item("ImageName"))
                                strValue = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & _
                                 "/ImageThumb/frmThumbNail.aspx?ImageName=" & Replace(strValue1, "/", "!~|") & _
                                 "&Width=80&Height=30"
                                If Not File.Exists(strValue) Then ' add by ravi on 06/07/2018
                                    strValue1 = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathSysImages) & "user.ico"
                                    strValue = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & _
                                     "/ImageThumb/frmThumbNail.aspx?ImageName=" & Replace(strValue1, "/", "!~|") & _
                                     "&Width=80&Height=30"
                                End If
                            End If

                        End If
                    End If


                    ' Welcome Message
                    HttpContext.Current.Response.Write("<td align='right' valign='middle' class='UserNameTD'><a>" & "Welcome " & UCase(Trim(CommonFxn.User.Name)) & "</a>")
                    'If Not IsDBNull(CommonFxn.User.UserPreferences.Item("LastLogin")) Then
                    '    HttpContext.Current.Response.Write("<a id='ALastLogin' name='ALastLogin' style='display:none;'>" & "You have last logged in on " & Format(CommonFxn.User.UserPreferences.Item("LastLogin"), "MMM d, yyyy hh:ss tt") & "</a>")
                    'End If
                    HttpContext.Current.Response.Write("</td>")

                    HttpContext.Current.Response.Write("<td class='UserProfileTD' valign='middle'>")
                    HttpContext.Current.Response.Write("<img id='lnkLogout'  class='UserProfileImg' rel='divLogOut' style='cursor: pointer;'  src='" & strValue & "' hspace='0' vspace='0'  title='User Profile' />")
                    HttpContext.Current.Response.Write("<div id='divLogOut'  class='UserProfileCss'>")
                    HttpContext.Current.Response.Write("<div><h3>Account & Setting</h3></div>")
                    HttpContext.Current.Response.Write("<div  style='width:10px;float:left;clear:left;'>")
                    'HttpContext.Current.Response.Write("<img src='" & strValue & "' hspace='0' vspace='0'  class='ProfileImg' />")
                    HttpContext.Current.Response.Write("</div>")
                    HttpContext.Current.Response.Write("<div style='width:150px;float:right;clear:right;'>")
                    HttpContext.Current.Response.Write("<table class='UserLinkTbl' width='100%'>")
                    dtLinks = GetNavConfigData("04")
                    For intLoop = 0 To dtLinks.Rows.Count - 1
                        If dtLinks.Rows(intLoop).Item("IsURLChanged") > 0 Then
                            strValue1 = "javascript:LoadLink(91," & Chr(34) & dtLinks.Rows(intLoop).Item("URLDescr") & Chr(34) & ")"
                        Else
                            strValue1 = Trim(dtLinks.Rows(intLoop).Item("URLDescr"))
                            strValue1 = Replace(strValue1, "##USER##", Chr(34) & CommonFxn.User.ID & Chr(34))
                            strValue1 = Replace(strValue1, "##SUPPLIER##", Chr(34) & Trim(CommonFxn.SystemValues.Item("SupplierURL")) & Chr(34))
                        End If

                        strValue = "<tr><td align='right'><a href='" & Replace(strValue1, "'", "&#39;") & "' " _
                            & " >" & Replace(Trim(dtLinks.Rows(intLoop).Item("CaptionName")), "'", "&#39;") & "</a></td></tr>"
                        HttpContext.Current.Response.Write(strValue)
                    Next

                    HttpContext.Current.Response.Write("<tr><td align='right'><a title='Logout'  href='javascript:jsLogMeOut()'>Logout</a></td></tr>")

                    HttpContext.Current.Response.Write("</table>")

                    HttpContext.Current.Response.Write("</div>")

                    HttpContext.Current.Response.Write("</div>")
                    HttpContext.Current.Response.Write("</td>")

                End If
            ElseIf CommonFxn.Buyer.LoggedIn Then
                strValue = "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/user.Png"
                HttpContext.Current.Response.Write("<td align='right' valign='middle' class='UserNameTD'><a>" & "Welcome " & UCase(Trim(CommonFxn.Buyer.BuyerName)) & "</a>")
                HttpContext.Current.Response.Write("</td>")

                HttpContext.Current.Response.Write("<td class='UserProfileTD' valign='middle'>")
                HttpContext.Current.Response.Write("<img id='lnkLogout'  class='UserProfileImg' rel='divLogOut' style='cursor: pointer;'  src='" & strValue & "' hspace='0' vspace='0'  title='User Profile' />")
                HttpContext.Current.Response.Write("<div id='divLogOut'  class='UserProfileCss'>")
                HttpContext.Current.Response.Write("<div><h3>Account Setting</h3></div>")
                HttpContext.Current.Response.Write("<div  style='width:10px;float:left;clear:left;'>")
                'HttpContext.Current.Response.Write("<img src='" & strValue & "' hspace='0' vspace='0'  class='ProfileImg' />")
                HttpContext.Current.Response.Write("</div>")
                HttpContext.Current.Response.Write("<div style='width:150px;float:right;clear:right;'>")

                HttpContext.Current.Response.Write("<table class='UserLinkTbl' width='100%'>")

                'dtLinks = GetNavConfigData("05")
                'For intLoop = 0 To dtLinks.Rows.Count - 1
                '    If dtLinks.Rows(0).Item("IsURLChanged") > 0 Then
                '        strValue1 = "javascript:LoadLink(91," & Chr(34) & dtLinks.Rows(0).Item("URLDescr") & Chr(34) & ")"
                '    Else
                '        strLinkID = Trim(dtLinks.Rows(0).Item("URLDescr"))
                '        strValue1 = "javascript:LoadLink(" & Val(strLinkID) & "," & Chr(34) & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & Chr(34) & ")"
                '    End If

                '    strValue = "<tr><td align='right'><a href='" & Replace(strValue1, "'", "&#39;") & "' " _
                '        & " >" & Replace(Trim(dtLinks.Rows(intLoop).Item("CaptionName")), "'", "&#39;") & "</a></td></tr>"
                '    HttpContext.Current.Response.Write(strValue)
                'Next

                HttpContext.Current.Response.Write("<tr><td align='right'><a title='My Profile'  href='javascript:LoadLink(114," & Chr(34) & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & Chr(34) & "," & Chr(34) & Trim(CommonFxn.Buyer.BuyerID) & Chr(34) & ")'>My Profile</a></td></tr>")

                HttpContext.Current.Response.Write("<tr><td align='right'><a title='Request History'  href='javascript:LoadLink(113," & Chr(34) & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & Chr(34) & ")'>Request History</a></td></tr>")
                HttpContext.Current.Response.Write("<tr><td align='right'><a title='Change Password'  href='javascript:LoadLink(115," & Chr(34) & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & Chr(34) & "," & Chr(34) & Trim(CommonFxn.Buyer.BuyerID) & Chr(34) & ")'>Change Password</a></td></tr>")
                HttpContext.Current.Response.Write("<tr><td align='right'><a title='Logout'  href='javascript:jsBuyerLogOut()'>Logout</a></td></tr>")

                HttpContext.Current.Response.Write("</table>")
                HttpContext.Current.Response.Write("</div>")
                HttpContext.Current.Response.Write("</div>")
                HttpContext.Current.Response.Write("</td>")
            Else

                If sPageKeyID = "55" Or sPageKeyID = "CAT_02" Then
                    HttpContext.Current.Response.Write("<td align='right' valign='middle' class='UserNameTD'><a>" & "Welcome Guest</a>")
                    HttpContext.Current.Response.Write("</td>")
                    '    HttpContext.Current.Response.Write("<td class='UserProfileLink' valign='middle'>")
                    'HttpContext.Current.Response.Write("<a href='javascript:LoadLink(112," & Chr(34) & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & Chr(34) & "," & Chr(34) & (sPageKeyID) & Chr(34) & ")' >Sing In</a>")

                    'HttpContext.Current.Response.Write("</td>")
                    HttpContext.Current.Response.Write("<td class='UserProfileLink' valign='middle'>")
                    HttpContext.Current.Response.Write("<a href='#login-box' class='login-window' >Sign In</a>")
                    HttpContext.Current.Response.Write("</td>")
                End If


            End If

            HttpContext.Current.Response.Write("</tr></table>")

            HttpContext.Current.Response.Write("</div>")
            HttpContext.Current.Response.Write("</td>")
            HttpContext.Current.Response.Write("</tr>")
            'Header Menu


        End Sub

        'Header Layout in Moduler View------------------------------By Deepak
        Public Sub GetHeaderNewsSelection(ByVal sPageType As String, Optional ByVal blnHeading As Boolean = False, Optional ByVal sHeading As String = "")
            Dim strValue As String
            If CommonFxn.User.LoggedIn Then
                strValue = Replace(LoadNews("285", 1), "|", Replace(Space(100), " ", "&nbsp;"))
            Else
                strValue = Replace(LoadNews("085", 1), "|", Replace(Space(100), " ", "&nbsp;"))
            End If



            HttpContext.Current.Response.Write("<tr>")
            HttpContext.Current.Response.Write("<td width='100%' colspan='3' align='left' valign='middle' class='TopHdrNews'>")

            If blnHeading And sHeading <> "" Then
                HttpContext.Current.Response.Write("<div style='float:left;clear:left;width:40%;' class='TopHdrNewsLeft'>")
                HttpContext.Current.Response.Write(sHeading)
                HttpContext.Current.Response.Write("</div>")
                HttpContext.Current.Response.Write("<div style='float:right;clear:right;width:55%;' class='TopHdrNewsRight'>")
                If Trim(strValue) <> "" Then
                    HttpContext.Current.Response.Write("<div class='scroller' id='scroller'> <div class='scrollingtext' id='scrollingtext'>")
                    If CommonFxn.User.LoggedIn Then
                        strValue = "<a style='text-decoration: none;' href='javascript:EditGenDef(" & Chr(34) & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & Chr(34) & "," & Chr(34) & "285" & Chr(34) & "," & Chr(34) & "05" & Chr(34) & ")'>" & strValue & "</a>"
                    End If
                    HttpContext.Current.Response.Write(strValue)
                    HttpContext.Current.Response.Write("</div></div>")
                Else
                    HttpContext.Current.Response.Write("&nbsp;")
                End If
                HttpContext.Current.Response.Write("</div>")
            Else
                If Trim(strValue) <> "" Then
                    HttpContext.Current.Response.Write("<div class='scroller' id='scroller'> <div class='scrollingtext' id='scrollingtext'>")
                    If CommonFxn.User.LoggedIn Then
                        strValue = " <a style='text-decoration: none;' href='javascript:EditGenDef(" & Chr(34) & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & Chr(34) & "," & Chr(34) & "285" & Chr(34) & "," & Chr(34) & "05" & Chr(34) & ")'>" & strValue & "</a>"
                    End If
                    HttpContext.Current.Response.Write(strValue)
                    HttpContext.Current.Response.Write("</div></div>")
                End If
            End If
            HttpContext.Current.Response.Write("</td>")
            HttpContext.Current.Response.Write("</tr>")
        End Sub

        'Footer Selection Modular Layout-----------------------------By Deepak

        Public Sub GetFooterSelection(ByVal sPageType As String, Optional ByVal FormConfigOption As Boolean = False, Optional ByVal RestoreVisibility As Boolean = False, Optional ByVal ShuffleVisibility As Boolean = False, Optional ByVal DashBoardViewVisibility As Boolean = True, Optional ByVal blnLeftMenu As Boolean = True, Optional ByVal blnRightMenu As Boolean = True)
            Dim intLoop As Integer
            Dim strLinkID, strValue, strValue1, strClientURL, sURLDescr As String : strClientURL = "" : strValue = "" : strValue1 = "" : sURLDescr = ""
            Dim dtLinks As DataTable
            HttpContext.Current.Response.Write("<tr>")
            HttpContext.Current.Response.Write("<td width='100%' colspan='3' align='right' valign='Top' class='FooterTbl'>")
            HttpContext.Current.Response.Write("<div class='FooterSection'><div class='FooterLeft'>")
            If blnLeftMenu Then

                dtLinks = GetNavConfigData("01", "02")
                If dtLinks.Rows.Count > 0 Then
                    If dtLinks.Rows(0).Item("IsURLChanged") > 0 Then
                        strClientURL = "javascript:LoadLink(91," & Chr(34) & dtLinks.Rows(0).Item("URLDescr") & Chr(34) & ")"
                    Else
                        strLinkID = Trim(dtLinks.Rows(0).Item("URLDescr"))
                        strClientURL = "javascript:LoadLink(" & Val(strLinkID) & "," & Chr(34) & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & Chr(34) & ")"
                    End If

                End If

                HttpContext.Current.Response.Write("<ul>")
                ' -- Format Center Bottom - Licensed to -----------------
                HttpContext.Current.Response.Write("<li>")
                HttpContext.Current.Response.Write("License to use&nbsp;-&nbsp;")
                HttpContext.Current.Response.Write("<a " & IIf(Trim(strClientURL) <> "", " href='" & Replace(strClientURL, "'", "&#39;") & "' ", "") & " " _
                    & " >" & Trim(CommonFxn.Company.Company.Item("CompanyName")) & "</a>")
                HttpContext.Current.Response.Write("</li>")
                ' -------------------------------------------------------


                ' -- Format Right Bottom - Maintained by ----------------
                HttpContext.Current.Response.Write("<li class='LILeftBorder'>")
                HttpContext.Current.Response.Write("Owned, Developed and Maintained by&nbsp;")
                HttpContext.Current.Response.Write("<a href='javascript:LoadLink(91," & Chr(34) & Trim(CommonFxn.SystemValues.Item("SupplierURL")) & Chr(34) & ")' " _
                    & " >" & Trim(CommonFxn.SystemValues.Item("SupplierName")) & "</a>")
                HttpContext.Current.Response.Write("</li>")
                ' -------------------------------------------------------
                HttpContext.Current.Response.Write("</ul>")
            End If
            HttpContext.Current.Response.Write("</div>")


            HttpContext.Current.Response.Write("<div class='FooterRight'>")

            If blnRightMenu Then

                HttpContext.Current.Response.Write("<ul>")
                ' -- Format Center Bottom - Dashboard Layout ------------
                If FormConfigOption And Val(CommonFxn.SystemValues.Item("Version")) > 2 And Trim(CommonFxn.User.ModuleID) = "" And DashBoardViewVisibility Then
                    HttpContext.Current.Response.Write("<li><a " & _
                        " onclick='javascript:ChangeDashboardView(" & IIf(CommonFxn.User.DashboardView > 0, "0", "1") & ")' " & _
                        " >")
                    HttpContext.Current.Response.Write("" & IIf(CommonFxn.User.DashboardView > 0, "Advance View", "Modular View") & "")
                    HttpContext.Current.Response.Write("</a></li>")
                End If
                ' -------------------------------------------------------

                ' -- Format Left Bottom - Disclaimer --------------------
                dtLinks = GetNavConfigData("07")
                For intLoop = 0 To dtLinks.Rows.Count - 1
                    sURLDescr = Trim(dtLinks.Rows(intLoop).Item("URLDescr"))
                    If Trim(sURLDescr) = "" Then Continue For

                    If Val(dtLinks.Rows(intLoop).Item("IsURLChanged")) > 0 Then
                        strValue1 = "javascript:LoadLink(91," & Chr(34) & Trim(sURLDescr) & Chr(34) & ")"
                    Else
                        strValue1 = Replace(sURLDescr, "##USER##", Chr(34) & CommonFxn.User.ID & Chr(34))
                        strValue1 = Replace(strValue1, "##APPPATH##", Chr(34) & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & Chr(34))
                        sURLDescr = Replace(strValue1, "##SUPPLIER##", Chr(34) & Trim(CommonFxn.SystemValues.Item("SupplierURL")) & Chr(34))
                    End If


                    HttpContext.Current.Response.Write("<li " & IIf((Not CommonFxn.User.LoggedIn Or Not DashBoardViewVisibility) And intLoop = 0, "", "class='LILeftBorder'") & "><a " & _
                        " onclick='" & Replace(strValue1, "'", "&#39;") & "' " & _
                        ">")
                    HttpContext.Current.Response.Write("" & Replace(Trim(dtLinks.Rows(intLoop).Item("CaptionName")), "'", "&#39;") & "")
                    HttpContext.Current.Response.Write("</a></li>")
                Next


                ' -- Format Right Bottom - Form Config ------------------
                If FormConfigOption And Trim(CommonFxn.User.ModuleID) = "" Then
                    HttpContext.Current.Response.Write("<li class='LILeftBorder'><a id='ancUser' name='ancUser' " _
                                         & " onclick='javascript:OpenFormParamEx(" & Chr(34) & "Reports/LoggedInUserReport.aspx" & Chr(34) & ", " & Chr(34) & "" & Chr(34) & ", " & Chr(34) & "" & Chr(34) & ", " & Chr(34) & "" & Chr(34) & ")' " _
                                         & " >")
                    HttpContext.Current.Response.Write("User")
                    HttpContext.Current.Response.Write("</a></li>")

                    If sPageType.ToUpper = "MYDASHBOARD" AndAlso CommonFxn.User.DashboardView < 1 Then
                        HttpContext.Current.Response.Write("<li class='LILeftBorder'><a id='ancRestoreFormContent' name='ancRestoreFormContent' " _
                        & " style='visibility: " & IIf(RestoreVisibility, "", "hidden") & "' " _
                        & " onclick='javascript:RestoreFormContent()' " _
                        & " >")
                        HttpContext.Current.Response.Write("Restore")
                        HttpContext.Current.Response.Write("<input type='hidden' id='hdRestoreFormContentPostAction' name='hdRestoreFormContentPostAction' value='' />")
                        HttpContext.Current.Response.Write("<input type='button' id='btnRestoreFormContentPostAction' name='btnRestoreFormContentPostAction' value='' onclick='javascript:RestoreFormContentPostAction()' style='display:none' />")
                        HttpContext.Current.Response.Write("</a></li>")
                    End If



                    If ShuffleVisibility And FormConfigOption And Val(CommonFxn.SystemValues.Item("Version")) > 2 And CommonFxn.User.DashboardView < 1 Then
                        HttpContext.Current.Response.Write("<li class='LILeftBorder'><a " _
                         & " style='visibility: " & IIf(ShuffleVisibility, "", "hidden") & "' " _
                         & " onclick='javascript:ShuffleFormContent(" & Chr(34) & "CS" & Chr(34) & ")' " _
                         & " >")
                        HttpContext.Current.Response.Write("Shuffle</a></li>")
                    End If
                End If

                HttpContext.Current.Response.Write("</ul>")

            End If

            HttpContext.Current.Response.Write("</div>")

            HttpContext.Current.Response.Write("<div class='clear'></div>")

            HttpContext.Current.Response.Write("</div></div>")


            ' -- Format Left Bottom - Copyright ---------------------
            HttpContext.Current.Response.Write("<div class='FooterBase'>")
            HttpContext.Current.Response.Write(Chr(169) & "2016-" + DateTime.Now.Year.ToString() + "&nbsp;")
            HttpContext.Current.Response.Write("<a href='javascript:LoadLink(91," & Chr(34) & Trim(CommonFxn.SystemValues.Item("ProductURL")) & Chr(34) & ")' >")
            'HttpContext.Current.Response.Write("Sales Generation & Order Management ")
            HttpContext.Current.Response.Write(Trim(CommonFxn.SystemValues.Item("ProductName")) & "")
            HttpContext.Current.Response.Write("</a>")

            HttpContext.Current.Response.Write(". All rights reserved.&nbsp;")
            HttpContext.Current.Response.Write("</div>")
            ' -- Format Left Bottom - Copyright ---------------------


            HttpContext.Current.Response.Write("</td>")
            HttpContext.Current.Response.Write("</tr>")
        End Sub

#End Region

#Region " Get Header Data "
        Public Sub GetHeaderLayout(ByVal intColumnCount As Int16, ByVal blnHome As Boolean, ByVal strAJAXObjName As String)
            Dim dtLinks As DataTable
            Dim strValue, strValue1, strWidth, strHeight, arrInfo() As String
            Dim blnBuyerEaseLogo As Boolean

            If intColumnCount > 0 Then
                HttpContext.Current.Response.Write("<tr>")
                HttpContext.Current.Response.Write("<td colspan='3' align='right' valign='bottom'>")
            End If
            HttpContext.Current.Response.Write("<table width='100%' border='0' cellpadding='0' cellspacing='0' id='header' style='BORDER-BOTTOM:red 1px solid'>")
            HttpContext.Current.Response.Write("<tr>")
            HttpContext.Current.Response.Write("<td width='7%' rowspan='2' align='right' valign='bottom'>")
            ' -- Format Left Top (Header) - Logo Image --------------------------------------------
            strValue = "" : strValue1 = "" : strWidth = "148" : strHeight = "42"
            dtLinks = GetNavConfigData("01", "02")
            If dtLinks.Rows.Count > 0 Then
                If dtLinks.Rows(0).Item("IsURLChanged") > 0 Then
                    strValue1 = "javascript:LoadLink(91," & Chr(34) & dtLinks.Rows(0).Item("URLDescr") & Chr(34) & ")"
                Else
                    strValue1 = dtLinks.Rows(0).Item("URLDescr")
                End If

                arrInfo = dtLinks.Rows(0).Item("AddOnInfo").Split("|")
                Try
                    strValue = arrInfo(0).Split("~")(2)
                    strWidth = arrInfo(1).Split("~")(2)
                    strHeight = arrInfo(2).Split("~")(2)
                Catch ex As Exception
                End Try
                If Trim(strValue) <> "" And UCase(Trim(strValue.Split(".")(0))) = "HOMEIMG" & "02" Then
                    strValue = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationOutput) _
                        & "" & Trim(strValue)
                Else
                    strValue = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationPath) _
                        & "sysImages\HomeImages\" & Trim(strValue)
                End If
            End If
            If Trim(strValue) <> "" Then
                strValue = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & _
                    "/ImageThumb/frmThumbNail.aspx?ImageName=" & Replace(strValue, "/", "!~|") & _
                    "&Width=" & strWidth & "&Height=" & strHeight & ""
                HttpContext.Current.Response.Write("<img style='cursor: pointer; max-width:none; margin-bottom:2px' " & IIf(Trim(strValue1) <> "", " onclick='" & Replace(strValue1, "'", "&#39;") & "' ", "") & " src='" & strValue & "' hspace='0' vspace='0'>")
            Else
                HttpContext.Current.Response.Write("&nbsp;")
            End If
            ' -------------------------------------------------------------------------------------
            HttpContext.Current.Response.Write("</td>")

            HttpContext.Current.Response.Write("<td width='3%' rowspan='2' align='right' valign='bottom'>")
            'HttpContext.Current.Response.Write("<img alt='' src='sysImages/Homeimages/headerGrayCurve.jpg' height='72' width='22' vspace='0' hspace='0' /></td>")
            HttpContext.Current.Response.Write("<td width='86%' align='left' colspan='3' valign='top' height='30'>")
            HttpContext.Current.Response.Write("<table width='100%' border='0' cellspacing='0' cellpadding='0'>")
            HttpContext.Current.Response.Write("<tr>")
            HttpContext.Current.Response.Write("<td>&nbsp;</td>")
            HttpContext.Current.Response.Write("<td nowrap colspan=2 width='52%' align='right' class='silver'>")

            ' -- Format Right Top Header Navigation -----------------------------------------------
            Dim intLoop As Integer
            dtLinks = GetNavConfigData("03")
            If blnHome Then             ' Home
                HttpContext.Current.Response.Write("<a href='javascript:LoadLink(" & IIf(CommonFxn.User.LoggedIn, 16, 17) & "," & Chr(34) & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & Chr(34) & ", 0)' class='AncHomePage'>Home</a>")
            End If
            For intLoop = 0 To dtLinks.Rows.Count - 1
                If blnHome Or intLoop > 0 Then HttpContext.Current.Response.Write("&nbsp;|")

                If dtLinks.Rows(intLoop).Item("IsURLChanged") > 0 Then
                    strValue1 = "javascript:LoadLink(91," & Chr(34) & dtLinks.Rows(intLoop).Item("URLDescr") & Chr(34) & ")"
                Else
                    strValue1 = Trim(dtLinks.Rows(intLoop).Item("URLDescr"))
                    strValue1 = Replace(strValue1, "##USER##", Chr(34) & CommonFxn.User.ID & Chr(34))
                    strValue1 = Replace(strValue1, "##SUPPLIER##", Chr(34) & Trim("https://RedleafSoftwares.com") & Chr(34))
                End If

                strValue = "&nbsp;<a href='" & Replace(strValue1, "'", "&#39;") & "' " _
                    & " class='AncHomePage'>" & Replace(Trim(dtLinks.Rows(intLoop).Item("CaptionName")), "'", "&#39;") & "</a>"
                HttpContext.Current.Response.Write(strValue)
            Next

            If CommonFxn.User.LoggedIn Then             ' Logout
                HttpContext.Current.Response.Write("&nbsp;|&nbsp;<a href='javascript:jsLogMeOut()' class='AncHomePage'>Logout</a>")
            End If
            ' -------------------------------------------------------------------------------------
            HttpContext.Current.Response.Write("&nbsp;</td>")

            HttpContext.Current.Response.Write("</tr>")
            HttpContext.Current.Response.Write("</table>")
            HttpContext.Current.Response.Write("</td>")

            ' Added 2 td to maintain the link of Right Side By Amit On 23-May-2015 Start
            HttpContext.Current.Response.Write("<td>")
            HttpContext.Current.Response.Write("</td>")
            HttpContext.Current.Response.Write("<td>")
            HttpContext.Current.Response.Write("</td>")
            ' Added 2 td to maintain the link of Right Side By Amit On 23-May-2015 End

            HttpContext.Current.Response.Write("</tr>")
            HttpContext.Current.Response.Write("<tr>")
            'HttpContext.Current.Response.Write("<td align='left' valign='bottom' class='silver'>")
            HttpContext.Current.Response.Write("<td align='left' valign='bottom'>")
            ' -- Format Time Zones ----------------------------------------------------------------
            HttpContext.Current.Response.Write("<table width='100%' border='0' bordercolor='navy' cellpadding='0' cellspacing='0' id='timezones'>")
            HttpContext.Current.Response.Write("<tr>")
            GetTimeZoneDetails(strAJAXObjName)

            HttpContext.Current.Response.Write("</tr>")
            HttpContext.Current.Response.Write("</table>")
            ' -------------------------------------------------------------------------------------
            HttpContext.Current.Response.Write("</td>")

            ' -------------------------- Added code for BuyerEase Logo on right side top header done by Amit Tiwari On 12-May-2015 Start ------------------------------------------- 
            HttpContext.Current.Response.Write("<td width='3%' rowspan='2' align='left' valign='bottom'>")
            'HttpContext.Current.Response.Write("<img alt='' src='sysImages/Homeimages/headerGrayCurveRight.jpg' height='72' width='22' vspace='0' hspace='0' /></td>")
            HttpContext.Current.Response.Write("</td>")
            ' Is BuyerEase Logo Show Or Hide
            blnBuyerEaseLogo = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~02~74")) = 0
            If blnBuyerEaseLogo = True Then
                HttpContext.Current.Response.Write("<td align='left' rowspan='2' valign='bottom'>")

                strValue = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationPath) _
                            & "sysImages\HomeImages\BuyereaseLogo.gif"

                If Trim(strValue) <> "" Then
                    strValue = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & _
                        "/ImageThumb/frmThumbNail.aspx?ImageName=" & Replace(strValue, "/", "!~|") & _
                        "&Width=170&Height=170"
                    HttpContext.Current.Response.Write("<img style='cursor: pointer; max-width:none; margin-bottom:2px' src='" & strValue & "' Onclick=javascript:window.open('http://www.BuyerEase.com') hspace='0' vspace='0'>")
                Else
                    HttpContext.Current.Response.Write("&nbsp;")
                End If

                HttpContext.Current.Response.Write("</td>")
            Else
            End If

            HttpContext.Current.Response.Write("</tr>")
            HttpContext.Current.Response.Write("</table>")
            HttpContext.Current.Response.Write("</td>")
            HttpContext.Current.Response.Write("<td>")
            HttpContext.Current.Response.Write("</td>")
            HttpContext.Current.Response.Write("<td>")
            HttpContext.Current.Response.Write("</td>")
            HttpContext.Current.Response.Write("</tr>")
            ' -------------------------- Added code for BuyerEase Logo on right side top header done by Amit Tiwari On 12-May-2015 End ------------------------------------------- 
        End Sub

#Region " Make Menu "
        Public Function MakeMenu(ByVal UserParam As String) As DataTable
            If Not CommonFxn.User.LoggedIn Then Return Nothing
            If Val(CommonFxn.User.UserPreferences.Item("ReportOnly")) > 0 Then Return Nothing

            Dim intLoop As Integer
            Dim strQry, strFirstParentID As String
            Dim ds As DataSet
            Dim dr As DataRow

            ' ------ Load an Empty Data Table -----------------------------------------
            strQry = "Select 0 As id, 0 As Parent_ID, Space(255) As Title, " & _
                " Space(255) As URL, Space(255) As Image, 0 As Sequence Where 1=2 "
            ' -------------------------------------------------------------------------
            ' ------ Load Menu Data ---------------------------------------------------
            strQry &= "         " & Chr(253) & "            " & _
                " Select mnu.MenuID, mnu.OptionName, '' As ParentID, '' As OptionID, '' As FormName, 1 As OpenMode " & _
                " From sysMenu mnu " & _
                " Where mnu.ParentID = '' And mnu.MenuID " & _
                " 	in (Select mnu1.ParentID From sysMenu mnu1 " & _
                " 		Inner Join OptionTable opt on opt.OptionID = mnu1.OptionID " & _
                "       Where Opt.Applicability in ('L', 'M', 'R') " & _
                "               And mnu1.ParentID = mnu.MenuID And Substring(mnu1.OptionID,1,6) " & _
                " 			        in (Select Substring(ur.OptionID,1,6) From UserRight ur " & _
                " 				        Where ur.UserID = '" & CommonFxn.User.ID & "' " & _
                "	                        And " & IIf(Trim(CommonFxn.SystemValues.Item("FeatureList")) = "", "1=2", "Opt.OptionID in (" & Trim(CommonFxn.SystemValues.Item("FeatureList")) & ",'401015000','401101000') ") & " " & _
                "                           And dbo.fnBitAndOperator(opt.ModuleAccess,'" & Trim(CommonFxn.SystemValues.Item("ModuleList")) & "') > 0 " & _
                "                           And Substring(ur.OptionID,1,6) = Substring(mnu1.OptionID,1,6)) ) " & _
                " UNION                     " & _
                " Select mnu.MenuID, mnu.OptionName, mnu.ParentID, mnu.OptionID, opt.FormName, opt.OpenMode " & _
                " From sysMenu mnu " & _
                " Inner Join OptionTable opt on opt.OptionID = mnu.OptionID " & _
                " Where Opt.Applicability in ('L', 'M', 'R') " & _
                "       And Substring(mnu.OptionID,1,6) " & _
                " 	        in (Select Substring(ur.OptionID,1,6) From UserRight ur " & _
                " 		            Where UserID = '" & CommonFxn.User.ID & "' " & _
                "	                        And " & IIf(Trim(CommonFxn.SystemValues.Item("FeatureList")) = "", "1=2", "Opt.OptionID in (" & Trim(CommonFxn.SystemValues.Item("FeatureList")) & ",'401015000','401101000') ") & " " & _
                "                           And dbo.fnBitAndOperator(opt.ModuleAccess,'" & Trim(CommonFxn.SystemValues.Item("ModuleList")) & "') > 0 " & _
                "                           And Substring(ur.OptionID,1,6) = Substring(mnu.OptionID,1,6)) " & _
                " ORDER BY ParentID, MenuID "
            ' -------------------------------------------------------------------------
            ds = CommonFxn.GetData(strQry)

            ' ------ Populate Menu Data -----------------------------------------------
            strFirstParentID = ""
            For intLoop = 0 To ds.Tables(1).Rows.Count - 1
                dr = ds.Tables(0).NewRow()
                dr("ID") = ds.Tables(1).Rows(intLoop).Item("MenuID")
                dr("Title") = IIf(Trim(ds.Tables(1).Rows(intLoop).Item("FormName")) <> "", Chr(187) & "&nbsp;", "") _
                    & "&nbsp;" & ds.Tables(1).Rows(intLoop).Item("OptionName") & "&nbsp;&nbsp;&nbsp;"
                ' dr("URL") = "javascript:LoadLink(92, '" & Replace(ds.Tables(1).Rows(intLoop).Item("FormName"), "'", "&#39;") & "'," & ds.Tables(1).Rows(intLoop).Item("OpenMode") & ",'" & Replace(UserParam, "'", "&#39;") & "')"
                dr("URL") = "javascript:OpenFormParam('" & Replace(ds.Tables(1).Rows(intLoop).Item("FormName"), "'", "&#39;") & "'," & ds.Tables(1).Rows(intLoop).Item("OpenMode") & ",'" & Replace(UserParam, "'", "&#39;") & "', '" & Replace(ds.Tables(1).Rows(intLoop).Item("OptionID"), "'", "&#39;") & "')"
                dr("Image") = ""    ' IIf(Trim(ds.Tables(1).Rows(intLoop).Item("FormName")) <> "", "dblarrow.gif", "")
                dr("Sequence") = intLoop + 1
                dr("Parent_id") = IIf(Trim(ds.Tables(1).Rows(intLoop).Item("ParentID")) = "", DBNull.Value, Trim(ds.Tables(1).Rows(intLoop).Item("ParentID")))
                ds.Tables(0).Rows.Add(dr)
                If Trim(strFirstParentID) = "" And Trim(ds.Tables(1).Rows(intLoop).Item("ParentID")) <> "" Then strFirstParentID = Trim(ds.Tables(1).Rows(intLoop).Item("ParentID"))
            Next
            ' -------------------------------------------------------------------------

            ' ------ Add My Profile Option --------------------------------------------
            dr = ds.Tables(0).NewRow()
            dr("ID") = "901098000"
            dr("Title") = Chr(187) & "&nbsp;&nbsp;My Profile&nbsp;&nbsp;&nbsp;"
            dr("URL") = "javascript:LoadLink(3, '" & CommonFxn.User.ID & "')"
            dr("Image") = ""    ' "dblarrow.gif"
            dr("Sequence") = intLoop + 1
            dr("Parent_id") = IIf(Trim(strFirstParentID) = "", DBNull.Value, Trim(strFirstParentID))
            ds.Tables(0).Rows.Add(dr)
            intLoop += 1
            ' -------------------------------------------------------------------------

            ' ------ Add Change Password ----------------------------------------------
            dr = ds.Tables(0).NewRow()
            dr("ID") = "901099000"
            dr("Title") = Chr(187) & "&nbsp;&nbsp;Change Password&nbsp;&nbsp;&nbsp;"

            dr("URL") = "javascript:LoadLink(4, '" & CommonFxn.User.ID & "')"
            dr("Image") = ""    ' "dblarrow.gif"
            dr("Sequence") = intLoop + 1
            dr("Parent_id") = IIf(Trim(strFirstParentID) = "", DBNull.Value, Trim(strFirstParentID))
            ds.Tables(0).Rows.Add(dr)
            intLoop += 1
            ' -------------------------------------------------------------------------
            Return ds.Tables(0)
        End Function
        Public Function GetMenuString(ByVal OptID As String) As String
            Dim strQry As String
            Dim ds As DataSet

            ' ------ Load Option Parameters -------------------------------------------
            strQry = " Select mnu.MenuID, mnu.OptionName, mnu.ParentID, mnu.OptionID, opt.FormName, opt.OpenMode " & _
                " From sysMenu mnu " & _
                " Inner Join OptionTable opt on opt.OptionID = mnu.OptionID " & _
                " Where Substring(mnu.OptionID,1,6) = '" & Mid(OptID, 1, 6) & "' "
            ds = CommonFxn.GetData(strQry)
            If ds.Tables(0).Rows.Count < 1 Then Return ""
            ' -------------------------------------------------------------------------

            ' ------ Build Fx String --------------------------------------------------
            GetMenuString = "OpenFormParam('" & Replace(ds.Tables(0).Rows(0).Item("FormName"), "'", "&#39;") & "', " _
                & ds.Tables(0).Rows(0).Item("OpenMode") & ", " _
                & "'" & "', " _
                & "'" & Replace(ds.Tables(0).Rows(0).Item("OptionID"), "'", "&#39;") & "', " _
                & "'" & "O" & "'" _
                & ")"
            ' -------------------------------------------------------------------------
        End Function


        Public Sub MakeC1Menu(ByVal c1Menu As C1Menu, ByVal UserParam As String)

            Dim vwMenu As DataView
            Dim strQry As String
            Dim ds As DataSet

            ' ------ Load Option Parameters -------------------------------------------
            strQry = " select DashboardView DASHBOARD from UserMaster where pUserID='" & CommonFxn.User.ID & "' AND DashboardView<>1 "
            ds = CommonFxn.GetData(strQry)
            '' ----- Load Menu Data -------------------------------------
            If ds.Tables(0).Rows.Count > 0 Then


                vwMenu = MakeMenu(UserParam).DefaultView()

                '' ----------------------------------------------------------
                CreateC1Menu(c1Menu, vwMenu)
            End If

        End Sub
        Public Sub CreateC1Menu(ByVal c1Menu As C1Menu, ByVal vwMenu As DataView, Optional ByVal IsItemClear As Boolean = True)
            Dim iloop As Integer
            Dim drMenu As DataRow
            Dim c1MenuItem As C1MenuItem
            Dim c1MenuDictionary As New Dictionary(Of String, C1MenuItem)()

            '' ----- Load Menu Data -------------------------------------
            vwMenu.Sort = "Parent_ID"

            '------------Clear Items ------------------------------------
            If IsItemClear Then c1Menu.Items.Clear()
            '------------------------------------------------------------

            For iloop = 0 To vwMenu.Count - 1
                drMenu = vwMenu(iloop).Row

                c1MenuItem = CreateC1MenuItem(drMenu)
                c1MenuDictionary.Add(Trim(drMenu("Id")), c1MenuItem)

                If drMenu("Parent_ID").ToString() = "" Then
                    c1Menu.Items.Add(c1MenuItem)
                ElseIf c1MenuDictionary.ContainsKey(Trim(drMenu("Parent_ID"))) Then
                    ' this is child menu item, add it to parent menu item: 
                    c1MenuDictionary(Trim(drMenu("Parent_ID"))).Items.Add(c1MenuItem)
                End If

                c1Menu.ClickToOpen = CBool(CommonFxn.User.ScreenType)

            Next
        End Sub
        Private Function CreateC1MenuItem(ByVal row As DataRow) As C1MenuItem
            Dim c1MenuItem As New C1MenuItem()
            c1MenuItem.Text = row("Title").ToString()
            c1MenuItem.Value = row("Id").ToString()
            c1MenuItem.NavigateUrl = row("URL").ToString()

            Dim strValue As String
            strValue = Trim(row("Image").ToString())
            If Trim(strValue) <> "" Then strValue = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "\sysImages\" & strValue
            c1MenuItem.ImageUrl = strValue
            Return c1MenuItem
        End Function
        Public Function CreateC1MenuItem(ByVal id As Integer, ByVal title As String, ByVal url As String, Optional ByVal image As String = "") As C1MenuItem
            Dim c1MenuItem As New C1MenuItem()
            c1MenuItem.Text = title
            c1MenuItem.Value = id
            c1MenuItem.NavigateUrl = url
            c1MenuItem.ImageUrl = image
            Return c1MenuItem
        End Function
        Public Sub CreateChildC1MenuItem(ByRef parentMenuItem As C1MenuItem, ByVal id As Integer, ByVal title As String, ByVal url As String, Optional ByVal image As String = "")
            Dim c1MenuItem As New C1MenuItem()
            c1MenuItem.Text = title
            c1MenuItem.Value = id
            c1MenuItem.NavigateUrl = url
            c1MenuItem.ImageUrl = image
            parentMenuItem.Items.Add(c1MenuItem)
        End Sub
#End Region

#Region " Time Zone "
        Public Sub GetTimeZoneDetails(ByVal strAJAXObjName As String, Optional ByVal blnView As Boolean = False)
            Dim intLoop As Int16
            Dim strQry, strZoneName, strZoneValue As String
            Dim dsTZ As DataSet

            ' -- Load Time Zone Settings ----------------------------------------------------------
            strQry = " Select Top 2 Zone1.MainDescr + Case Zone1.Abbrv When '' Then '' Else ' ['+ Zone1.Abbrv +']' End as Description, " & _
                " Zone1.MainDescr+'|'+Zone1.Abbrv+'|'+convert(varchar,Zone1.NumVal1)+'|'+Zone1.pGenRowID as ReturnValues " & _
                " From (Select Distinct ISNULL((Case sys.MainID When '02' Then um.TimeZoneID1 Else um.TimeZoneID2 End),sys.SubDescr) as TimeZoneID, sys.MainID " & _
                "	From SysData22 sys " & _
                "	Left Join UserMaster um on um.pUserID= " & IIf(Trim(CommonFxn.User.ID) = "", "'DEL0000002'", "'" & CommonFxn.User.ID & "'") & " " & _
                "	Where sys.GenID = '02') tz " & _
                " Inner Join GenMst Zone1 on tz.TimeZoneID = Zone1.pGenRowID " '& _
            '" Order by tz.MainID, tz.TimeZoneID "      Change By Virendra Singh, 19-06-2015, Comment: Not Comming in Change Order
            dsTZ = CommonFxn.GetData(strQry)
            ' -------------------------------------------------------------------------------------

            ' -- Format Time Zone Settings --------------------------------------------------------
            For intLoop = 0 To 2
                strZoneName = "Local Time" : strZoneValue = "Local Time"
                If intLoop > 0 And intLoop <= dsTZ.Tables(0).Rows.Count Then
                    strZoneName = dsTZ.Tables(0).Rows(intLoop - 1).Item("Description")
                    strZoneValue = dsTZ.Tables(0).Rows(intLoop - 1).Item("ReturnValues")
                End If
                HttpContext.Current.Response.Write("<td width='20%' align='center' style='margin-top:20px;'>")
                HttpContext.Current.Response.Write("<input type='text' id='txtZone_" & intLoop & "' name='txtZone_" & intLoop & "' class='" & IIf(blnView, "InpNoBorder_A AnchorTZone", "AncHomePage InputNoBorder") & "' " _
                    & " style='width:98%; height:15px; " & IIf(intLoop = 0, "", "cursor: pointer; ") & "text-align: center' readonly " _
                    & IIf(intLoop = 0, "", "onclick='SelectTimeZone(" & (intLoop) & ", " & Chr(34) & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & Chr(34) & ")' ") _
                    & " value='" & Trim(strZoneName) & "' />")
                HttpContext.Current.Response.Write("<input type='text' id='txtDate_" & intLoop & "' name='txtDate_" & intLoop & "' class='" & IIf(blnView, "InpNoBorder_A AnchorTZone", "AncHomePage InputNoBorder XXSmall") & "' " _
                    & " style='width:98%; height:14px; TEXT-ALIGN: center' value='Date' readonly/> ")
                HttpContext.Current.Response.Write("<input type='hidden' id='hdValue_" & intLoop & "' name='hdValue_" & intLoop & "' " _
                    & " value='" & Trim(strZoneValue) & "' />")
                HttpContext.Current.Response.Write("<input type='text' id='txtTime_" & intLoop & "' name='txtTime_" & intLoop & "' class='" & IIf(blnView, "InpNoBorder_A AnchorTZone", "AncHomePage InputNoBorder XXSmall") & "' " _
                    & " style='width:70%; height:14px; TEXT-ALIGN: center' value='Time' readonly>")
                HttpContext.Current.Response.Write("<input type='text' id='txtHiddenCaption_" & intLoop & "' name='txtHiddenCaption_" & intLoop & "' style='width:0;height:0;Font-size:6px' " _
                    & " onfocus='SetTimeZone(" & intLoop & "," & strAJAXObjName & ")' " _
                    & " value='" & Trim(strZoneName) & "' > ")
                HttpContext.Current.Response.Write("</td>")
            Next
            ' -------------------------------------------------------------------------------------
        End Sub
        Public Function SaveTimeZones(ByVal intTimeZone As Int16, ByVal strTimeZoneID As String) As Int16
            Dim strQry As String
            Dim intSuccess As Int16
            intTimeZone = IIf(intTimeZone = 0 Or intTimeZone = 2, 2, 1)      'Change By Virendra Singh, 19-06-2015, Comment: Add "Or" condition, By Default update Timezone1 every time
            strQry = "Update UserMaster Set TimeZoneID" & intTimeZone & " = " & _
                " " & IIf(Trim(strTimeZoneID) = "", "null", "'" & Trim(strTimeZoneID) & "'") & " " & _
               " Where pUserID = '" & CommonFxn.User.ID & "' "
            intSuccess = CommonFxn.ExecuteQuery(strQry)
            Return intSuccess
        End Function
#End Region

#Region " Get News Data "
        Public Sub GetHeaderNews()
            Dim strValue, strValue1 As String
            HttpContext.Current.Response.Write("<td colspan='" & IIf(CommonFxn.User.LoggedIn, 2, 3) & "' align='right' valign='middle'>")

            strValue = "" : strValue1 = ""
            If CommonFxn.User.LoggedIn Then
                ' Welcome Message
                strValue = "Welcome " & UCase(Trim(CommonFxn.User.Name)) & ", "
                If Not IsDBNull(CommonFxn.User.UserPreferences.Item("LastLogin")) Then
                    strValue &= " You have last logged in on " & Format(CommonFxn.User.UserPreferences.Item("LastLogin"), "MMM d, yyyy hh:ss tt") & " "
                End If
                strValue1 = "" & LoadNews("285")
                strValue &= IIf(Trim(strValue1) = "", "", "|") & strValue1
            Else
                strValue = Replace(LoadNews("085"), "|", Replace(Space(120), " ", "&nbsp;"))
            End If

            strValue = Replace(strValue, "|", Replace(Space(120), " ", "&nbsp;"))
            If Trim(strValue) <> "" Then
                HttpContext.Current.Response.Write("<marquee id='news' style='width:" & IIf(CommonFxn.User.LoggedIn, "400px'", IIf(CommonFxn.User.ScreenType = 0, "1024px' ", "800px'")) & " onmouseover='news.stop();' onmouseout='news.start();' scrolldelay='120' scrollamount='10' direction='left' >")
                If CommonFxn.User.LoggedIn Then
                    strValue = "<a class='AncHomePage' href='javascript:EditGenDef(" & Chr(34) & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & Chr(34) & "," & Chr(34) & "285" & Chr(34) & "," & Chr(34) & "05" & Chr(34) & ")'>" & strValue & "</a>"
                End If
                HttpContext.Current.Response.Write(strValue)
                HttpContext.Current.Response.Write("</marquee>")
            Else
                HttpContext.Current.Response.Write("&nbsp;")
            End If
            HttpContext.Current.Response.Write("</td>")
        End Sub
        Private Function LoadNews(ByVal strNewsGenID As String, Optional ByVal iDashboardView As Int16 = 0) As String
            Dim intLoop As Int16
            Dim strNews, strQry As String
            Dim ds As DataSet

            strQry = " Select MainDescr From GenMst " & _
                " Where GenID = '" & strNewsGenID & "' and recEnable = 1 " & _
                " Order by numVal1 "
            ds = CommonFxn.GetData(strQry)

            strNews = ""
            For intLoop = 0 To ds.Tables(0).Rows.Count - 1
                strNews &= IIf(Trim(strNews) = "", "", "|") & "<span class='" & IIf(iDashboardView > 0, "AnchorDefault_2", "AncHomePage") & "'> " & ds.Tables(0).Rows(intLoop).Item("MainDescr") & "</span>"
            Next
            Return strNews
        End Function
#End Region
#End Region

#Region " Get Middle Section Images "
        Public Sub GetMiddleSectionLayout(ByVal strContextID As String)

            HttpContext.Current.Response.Write("<table width='100%' border='0' cellpadding='5' cellspacing='0' id='footer'>")
            ' -- Format Middle Section ------------------------------------------------------------
            Dim intLoop As Integer
            Dim strValue, strValue1, strWidth, strHeight, arrInfo() As String
            Dim dtLinks As DataTable
            dtLinks = GetNavConfigData(strContextID)
            For intLoop = 0 To dtLinks.Rows.Count - 1

                HttpContext.Current.Response.Write("<tr><td class='NinePX'>&nbsp;</td></tr>")
                HttpContext.Current.Response.Write("<tr>")
                HttpContext.Current.Response.Write("<td align='center'>")

                strValue = "" : strValue1 = "" : strWidth = "" : strHeight = ""
                If Trim(dtLinks.Rows(intLoop).Item("URLDescr")) <> "" Then
                    strValue1 = "javascript:LoadLink(91," & Chr(34) & dtLinks.Rows(intLoop).Item("URLDescr") & Chr(34) & ")"
                End If

                arrInfo = dtLinks.Rows(intLoop).Item("AddOnInfo").Split("|")
                Try
                    strValue = arrInfo(0).Split("~")(2)
                    strWidth = arrInfo(1).Split("~")(2)
                    strHeight = arrInfo(2).Split("~")(2)
                Catch ex As Exception
                End Try
                If Trim(strValue) <> "" And UCase(Trim(strValue.Split(".")(0))) = "HOMEIMG" & Trim(dtLinks.Rows(intLoop).Item("SubID")) Then
                    strValue = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationOutput) _
                        & "" & Trim(strValue)
                Else
                    strValue = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationPath) _
                        & "sysImages\HomeImages\" & Trim(strValue)
                End If

                If Trim(strValue) <> "" Then
                    strValue = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & _
                        "/ImageThumb/frmThumbNail.aspx?ImageName=" & Replace(strValue, "/", "!~|") & _
                        "&Width=" & strWidth & "&Height=" & strHeight & ""
                    HttpContext.Current.Response.Write("<img " & IIf(Trim(strValue1) <> "", " style='cursor: pointer' onclick='" & Replace(strValue1, "'", "&#39;") & "' ", "") & " src='" & strValue & "' hspace='0' vspace='0'>")
                Else
                    HttpContext.Current.Response.Write("&nbsp;")
                End If

                HttpContext.Current.Response.Write("</td>")
                HttpContext.Current.Response.Write("</tr>")
            Next
            ' -------------------------------------------------------------------------------------
            HttpContext.Current.Response.Write("</table>")
        End Sub
#End Region

#Region " Get Footer Data "
        Public Sub GetFooterLayout(ByVal intColumnCount As Int16, Optional ByVal FormConfigOption As Boolean = False, Optional ByVal RestoreVisibility As Boolean = False, Optional ByVal ShuffleVisibility As Boolean = False)
            Dim intLoop As Integer
            Dim strValue, strValue1, sURLDescr, strClientURL As String
            Dim dtLinks As DataTable

            dtLinks = GetNavConfigData("01", "02")
            strClientURL = ""
            If dtLinks.Rows.Count > 0 Then
                If dtLinks.Rows(0).Item("IsURLChanged") > 0 Then
                    strClientURL = "javascript:LoadLink(91," & Chr(34) & dtLinks.Rows(0).Item("URLDescr") & Chr(34) & ")"
                Else
                    strClientURL = dtLinks.Rows(0).Item("URLDescr")
                End If
            End If

            dtLinks = GetNavConfigData("07")

            If intColumnCount > 0 Then
                HttpContext.Current.Response.Write("<tr>")
                HttpContext.Current.Response.Write("<td colspan='" & intColumnCount & "' align='center' valign='middle'>")
            End If

            HttpContext.Current.Response.Write("<table width='100%' border='0' cellpadding='0' cellspacing='0' id='footer'>")

            ' === Row 1 ===========================================================================
            HttpContext.Current.Response.Write("<tr height='20px' class='silver'>")
            ' -- Format Left Bottom - Copyright ---------------------
            HttpContext.Current.Response.Write("<td width='30%' align='left' valign='bottom' class=''>")
            HttpContext.Current.Response.Write(Chr(169) & "2006&nbsp;")
            HttpContext.Current.Response.Write("<a href='javascript:LoadLink(91," & Chr(34) & Trim(CommonFxn.SystemValues.Item("ProductURL")) & Chr(34) & ")' " _
                & " class='AncHomePage'>" & Trim(CommonFxn.SystemValues.Item("ProductName")) & "</a>")
            HttpContext.Current.Response.Write(". All rights reserved.&nbsp;")
            HttpContext.Current.Response.Write("</td>")
            ' -------------------------------------------------------

            ' -- Format Center Bottom - Licensed to -----------------
            HttpContext.Current.Response.Write("<td width='40%' align='center' valign='bottom' class=''>")
            HttpContext.Current.Response.Write("License to use&nbsp;-&nbsp;")
            HttpContext.Current.Response.Write("<a " & IIf(Trim(strClientURL) <> "", " href='" & Replace(strClientURL, "'", "&#39;") & "' ", "") & " " _
                & " class='AncHomePage'>" & Trim(CommonFxn.Company.Company.Item("CompanyName")) & "</a>")
            HttpContext.Current.Response.Write("</td>")
            ' -------------------------------------------------------

            ' -- Format Right Bottom - Maintained by ----------------
            HttpContext.Current.Response.Write("<td width='30%' align='right' valign='bottom' class=''>")
            HttpContext.Current.Response.Write("Owned, Developed and Maintained by&nbsp;")
            HttpContext.Current.Response.Write("<a href='javascript:LoadLink(91," & Chr(34) & Trim(CommonFxn.SystemValues.Item("SupplierURL")) & Chr(34) & ")' " _
                & " class='AncHomePage'>" & Trim(CommonFxn.SystemValues.Item("SupplierName")) & "</a>")
            HttpContext.Current.Response.Write("</td>")
            ' -------------------------------------------------------
            HttpContext.Current.Response.Write("</tr>")
            ' =====================================================================================

            ' === Row 2 ===========================================================================
            HttpContext.Current.Response.Write("<tr>")
            ' -- Format Left Bottom - Disclaimer --------------------
            HttpContext.Current.Response.Write("<td width='30%' align='left' valign='top' class='GroupBorderTop'>")
            If dtLinks.Rows.Count > 0 Then
                HttpContext.Current.Response.Write("<table width='100%' border='0' cellpadding='0' cellspacing='0'>")
                HttpContext.Current.Response.Write("<tr height='22px'>")
                For intLoop = 0 To dtLinks.Rows.Count - 1
                    If intLoop > 0 Then HttpContext.Current.Response.Write("<td width='1%' align='right' valign='middle' class='white'>&nbsp;</td>")

                    sURLDescr = Trim(dtLinks.Rows(intLoop).Item("URLDescr"))
                    If Trim(sURLDescr) = "" Then Continue For

                    If Val(dtLinks.Rows(intLoop).Item("IsURLChanged")) > 0 Then
                        strValue1 = "javascript:LoadLink(91," & Chr(34) & Trim(sURLDescr) & Chr(34) & ")"
                    Else
                        strValue1 = Replace(sURLDescr, "##USER##", Chr(34) & CommonFxn.User.ID & Chr(34))
                        sURLDescr = Replace(strValue1, "##SUPPLIER##", Chr(34) & Trim(CommonFxn.SystemValues.Item("SupplierURL")) & Chr(34))
                    End If


                    HttpContext.Current.Response.Write("<td nowrap width='1%' align='center' valign='middle' " & _
                        " onclick='" & Replace(strValue1, "'", "&#39;") & "' " & _
                        " style='Font-Size: 9px; cursor:pointer' class='silver GroupBorderLeft GroupBorderRight GroupBorderBottom questext Italic'>")
                    HttpContext.Current.Response.Write("&nbsp;" & Replace(Trim(dtLinks.Rows(intLoop).Item("CaptionName")), "'", "&#39;") & "&nbsp;")

                    'strValue = "&nbsp;<a href='" & Replace(strValue1, "'", "&#39;") & "' " _
                    '    & " class='Questext Italic' style='Font-Size: 9px'>" _
                    '    & Replace(Trim(dtLinks.Rows(intLoop).Item("CaptionName")), "'", "&#39;") & "</a>&nbsp;"

                    'HttpContext.Current.Response.Write("<td nowrap width='1%' align='center' valign='middle' " _
                    '    & " style='cursor:pointer' class='silver GroupBorderLeft GroupBorderRight GroupBorderBottom'>")
                    'HttpContext.Current.Response.Write(strValue)
                    HttpContext.Current.Response.Write("</td>")
                Next
                HttpContext.Current.Response.Write("<td width='" & (100 - dtLinks.Rows.Count - dtLinks.Rows.Count + 1) & "%' " _
                    & " align='right' valign='middle' class='white'>&nbsp;</td>")
                HttpContext.Current.Response.Write("</tr>")
                HttpContext.Current.Response.Write("</table>")
            Else : HttpContext.Current.Response.Write("&nbsp;")
            End If
            HttpContext.Current.Response.Write("</td>")
            ' -------------------------------------------------------

            ' -- Format Center Bottom - Dashboard Layout ------------
            HttpContext.Current.Response.Write("<td width='40%' align='right' valign='top' class='GroupBorderTop'>")
            If FormConfigOption And Val(CommonFxn.SystemValues.Item("Version")) > 2 And Trim(CommonFxn.User.ModuleID) = "" Then
                HttpContext.Current.Response.Write("<table width='100%' border='0' cellpadding='0' cellspacing='0'>")
                HttpContext.Current.Response.Write("<tr height='22px'>")
                HttpContext.Current.Response.Write("<td width='49%' align='right' valign='middle' class='white'>&nbsp;</td>")


                HttpContext.Current.Response.Write("<td nowrap width='2%' align='center' valign='middle' " & _
                    " onclick='javascript:ChangeDashboardView(" & IIf(CommonFxn.User.DashboardView > 0, "0", "1") & ")' " & _
                    " style='Font-Size: 9px; cursor:pointer' class='silver GroupBorderLeft GroupBorderRight GroupBorderBottom questext Italic'>")
                HttpContext.Current.Response.Write("&nbsp;Switch to " & IIf(CommonFxn.User.DashboardView > 0, "Advance View", "Modular View") & "&nbsp;")
                HttpContext.Current.Response.Write("</td>")

                HttpContext.Current.Response.Write("<td width='49%' align='right' valign='middle' class='white'>&nbsp;</td>")
                HttpContext.Current.Response.Write("</tr>")
                HttpContext.Current.Response.Write("</table>")
            Else : HttpContext.Current.Response.Write("&nbsp;")
            End If
            HttpContext.Current.Response.Write("</td>")
            ' -------------------------------------------------------

            ' -- Format Right Bottom - Form Config ------------------
            HttpContext.Current.Response.Write("<td width='30%' align='right' valign='top' class='GroupBorderTop'>")
            If FormConfigOption And Trim(CommonFxn.User.ModuleID) = "" Then
                HttpContext.Current.Response.Write("<table width='100%' border='0' cellpadding='0' cellspacing='0'>")
                HttpContext.Current.Response.Write("<tr height='22px'>")
                HttpContext.Current.Response.Write("<td width='96%' align='right' valign='middle' class='white'>")

                HttpContext.Current.Response.Write("<td id='ancUser' name='ancUser' " _
                                     & " style='cursor:pointer; Font-Size: 9px' onclick='javascript:OpenFormParamEx(" & Chr(34) & "Reports/LoggedInUserReport.aspx" & Chr(34) & ", " & Chr(34) & "" & Chr(34) & ", " & Chr(34) & "" & Chr(34) & ", " & Chr(34) & "" & Chr(34) & ")' " _
                                     & " width='1%' align='right' valign='middle' class='silver GroupBorderLeft GroupBorderRight GroupBorderBottom'>")
                HttpContext.Current.Response.Write("&nbsp;User&nbsp;")
                HttpContext.Current.Response.Write("</td>")

                HttpContext.Current.Response.Write("<td id='ancRestoreFormContent' name='ancRestoreFormContent' " _
                     & " style='cursor:pointer; Font-Size: 9px; visibility: " & IIf(RestoreVisibility, "", "hidden") & "' " _
                     & " onclick='javascript:RestoreFormContent()' " _
                     & " width='1%' align='right' valign='middle' class='silver GroupBorderLeft GroupBorderRight GroupBorderBottom'>")
                HttpContext.Current.Response.Write("&nbsp;Restore&nbsp;")
                HttpContext.Current.Response.Write("<input type='hidden' id='hdRestoreFormContentPostAction' name='hdRestoreFormContentPostAction' value='' />")
                HttpContext.Current.Response.Write("<input type='button' id='btnRestoreFormContentPostAction' name='btnRestoreFormContentPostAction' value='' onclick='javascript:RestoreFormContentPostAction()' style='display:none' />")
                HttpContext.Current.Response.Write("</td>")

                HttpContext.Current.Response.Write("<td width='1%' align='right' valign='middle' class='white'>&nbsp;</td>")
                If ShuffleVisibility And FormConfigOption And Val(CommonFxn.SystemValues.Item("Version")) > 2 And CommonFxn.User.DashboardView < 1 Then
                    HttpContext.Current.Response.Write("<td width='1%' align='right' valign='middle' " _
                     & " style='cursor:pointer; Font-Size: 9px; visibility: " & IIf(ShuffleVisibility, "", "hidden") & "' " _
                     & " onclick='javascript:ShuffleFormContent(" & Chr(34) & "CS" & Chr(34) & ")' " _
                     & " width='1%' align='right' valign='middle' class='silver GroupBorderLeft GroupBorderRight GroupBorderBottom'>")
                    HttpContext.Current.Response.Write("&nbsp;Shuffle&nbsp;</td>")
                End If
                HttpContext.Current.Response.Write("</tr>")
                HttpContext.Current.Response.Write("</table>")
            Else : HttpContext.Current.Response.Write("&nbsp;")
            End If
            HttpContext.Current.Response.Write("</td>")
            ' -------------------------------------------------------

            HttpContext.Current.Response.Write("</tr>")
            ' =====================================================================================

            HttpContext.Current.Response.Write("</table>")
            If intColumnCount > 0 Then HttpContext.Current.Response.Write("</td></tr>")
        End Sub
        Public Sub GetFooterLayoutV1(ByVal intColumnCount As Int16)
            If intColumnCount > 0 Then
                HttpContext.Current.Response.Write("<tr>")
                HttpContext.Current.Response.Write("<td colspan='" & intColumnCount & "' align='center' valign='middle' class='BorderPageBottom silver'>")
            End If

            HttpContext.Current.Response.Write("<table width='100%' border='0' cellpadding='0' cellspacing='0' id='footer'>")
            HttpContext.Current.Response.Write("<tr>")
            HttpContext.Current.Response.Write("<td nowrap width='30%' height='20' align='left'>")
            ' -- Format Left Bottom (Footer) ------------------------------------------------------
            Dim intLoop As Integer
            Dim strValue, strValue1 As String
            Dim dtLinks As DataTable
            dtLinks = GetNavConfigData("07")
            For intLoop = 0 To dtLinks.Rows.Count - 1
                If intLoop > 0 Then HttpContext.Current.Response.Write("&nbsp;|")

                If dtLinks.Rows(intLoop).Item("IsURLChanged") > 0 Then
                    strValue1 = "javascript:LoadLink(91," & Chr(34) & dtLinks.Rows(intLoop).Item("URLDescr") & Chr(34) & ")"
                Else
                    strValue1 = Replace(dtLinks.Rows(intLoop).Item("URLDescr"), "##USER##", Chr(34) & CommonFxn.User.ID & Chr(34))
                End If

                strValue = "&nbsp;<a href='" & Replace(strValue1, "'", "&#39;") & "' " _
                    & " class='AncHomePage'>" & Replace(Trim(dtLinks.Rows(intLoop).Item("CaptionName")), "'", "&#39;") & "</a>"
                HttpContext.Current.Response.Write(strValue)
            Next
            'HttpContext.Current.Response.Write("&nbsp;<a href='javascript:LoadLink(70,71)' class='AncHomePage'>Disclaimer</a>")
            'HttpContext.Current.Response.Write("&nbsp;|&nbsp;<A class='AncHomePage' href='javascript:LoadLink(70,72)'>Security Policy</A>")
            'HttpContext.Current.Response.Write("&nbsp;|&nbsp;<A class='AncHomePage' href='javascript:LoadLink(70,73)'>License to Use</A> ")
            ' -------------------------------------------------------------------------------------
            HttpContext.Current.Response.Write("&nbsp;</td>")

            HttpContext.Current.Response.Write("<td width='30%' align='center' class='AncHomePage'>")

            HttpContext.Current.Response.Write(Chr(169) & "2006&nbsp;")
            HttpContext.Current.Response.Write("<a href='javascript:LoadLink(20," & Chr(34) & Chr(34) & ")' class='AncHomePage'>" & Trim(CommonFxn.SystemValues.Item("ProductName")) & "</a>")
            HttpContext.Current.Response.Write(". All rights reserved.&nbsp;")
            HttpContext.Current.Response.Write("</td>")
            HttpContext.Current.Response.Write("<td width='40%' align='right' class='AncHomePage'>")
            HttpContext.Current.Response.Write("Maintained by&nbsp;")
            HttpContext.Current.Response.Write("<a href='javascript:LoadLink(21," & Chr(34) & Chr(34) & ")' class='AncHomePage'>" & Trim(CommonFxn.SystemValues.Item("SupplierName")) & "</a>")
            HttpContext.Current.Response.Write("</td>")
            HttpContext.Current.Response.Write("</tr>")
            HttpContext.Current.Response.Write("</table>")

            If intColumnCount > 0 Then HttpContext.Current.Response.Write("</td></tr>")
        End Sub
        Public Sub GetFooterLayoutV5(ByVal intColumnCount As Int16, Optional ByVal FormConfigOption As Boolean = False, Optional ByVal RestoreVisibility As Boolean = False, Optional ByVal ShuffleVisibility As Boolean = False)
            Dim intLoop As Integer
            Dim strValue, strValue1, sURLDescr, strClientURL As String
            Dim dtLinks As DataTable

            dtLinks = GetNavConfigData("01", "02")
            strClientURL = ""
            If dtLinks.Rows.Count > 0 Then
                If dtLinks.Rows(0).Item("IsURLChanged") > 0 Then
                    strClientURL = "javascript:LoadLink(91," & Chr(34) & dtLinks.Rows(0).Item("URLDescr") & Chr(34) & ")"
                Else
                    strClientURL = dtLinks.Rows(0).Item("URLDescr")
                End If
            End If

            dtLinks = GetNavConfigData("07")

            If intColumnCount > 0 Then
                HttpContext.Current.Response.Write("<tr>")
                HttpContext.Current.Response.Write("<td colspan='" & intColumnCount & "' align='center' valign='middle'>")
            End If

            HttpContext.Current.Response.Write("<table width='100%' border='0' cellpadding='0' cellspacing='0' id=''>")

            ' === Row 1 ===========================================================================
            HttpContext.Current.Response.Write("<tr height='20px' class=''>")
            ' -- Format Left Bottom - Copyright ---------------------
            HttpContext.Current.Response.Write("<td width='30%' align='left' valign='bottom' class=''>")

            HttpContext.Current.Response.Write(Chr(169) & "2006&nbsp;")

            HttpContext.Current.Response.Write("<a href='javascript:LoadLink(91," & Chr(34) & Trim(CommonFxn.SystemValues.Item("ProductURL")) & Chr(34) & ")' " _
                & " class=''>" & Trim(CommonFxn.SystemValues.Item("ProductName")) & "</a>")
            HttpContext.Current.Response.Write(". All rights reserved.&nbsp;")
            HttpContext.Current.Response.Write("</td>")
            ' -------------------------------------------------------

            ' -- Format Center Bottom - Licensed to -----------------
            HttpContext.Current.Response.Write("<td width='40%' align='center' valign='bottom' class=''>")
            HttpContext.Current.Response.Write("License to use&nbsp;")
            HttpContext.Current.Response.Write("<a " & IIf(Trim(strClientURL) <> "", " href='" & Replace(strClientURL, "'", "&#39;") & "' ", "") & " " _
                & " class=''>" & Trim(CommonFxn.Company.Company.Item("CompanyName")) & "</a>")
            HttpContext.Current.Response.Write("</td>")
            ' -------------------------------------------------------

            ' -- Format Right Bottom - Maintained by ----------------
            HttpContext.Current.Response.Write("<td width='30%' align='right' valign='bottom' class=''>")
            HttpContext.Current.Response.Write("Maintained by&nbsp;")
            HttpContext.Current.Response.Write("<a href='javascript:LoadLink(91," & Chr(34) & Trim(CommonFxn.SystemValues.Item("SupplierURL")) & Chr(34) & ")' " _
                & " class=''>" & Trim(CommonFxn.SystemValues.Item("SupplierName")) & "</a>&nbsp;&nbsp;&nbsp;&nbsp;")
            HttpContext.Current.Response.Write("</td>")
            ' -------------------------------------------------------
            HttpContext.Current.Response.Write("</tr>")
            ' =====================================================================================

            '' === Row 2 ===========================================================================
            'HttpContext.Current.Response.Write("<tr>")
            '' -- Format Left Bottom - Disclaimer --------------------
            'HttpContext.Current.Response.Write("<td width='30%' align='left' valign='top' class='GroupBorderTop'>")
            'If dtLinks.Rows.Count > 0 Then
            '    HttpContext.Current.Response.Write("<table width='100%' border='0' cellpadding='0' cellspacing='0'>")
            '    HttpContext.Current.Response.Write("<tr height='22px'>")
            '    For intLoop = 0 To dtLinks.Rows.Count - 1
            '        If intLoop > 0 Then HttpContext.Current.Response.Write("<td width='1%' align='right' valign='middle' class='white'>&nbsp;</td>")

            '        sURLDescr = Trim(dtLinks.Rows(intLoop).Item("URLDescr"))
            '        If Trim(sURLDescr) = "" Then Continue For

            '        If Val(dtLinks.Rows(intLoop).Item("IsURLChanged")) > 0 Then
            '            strValue1 = "javascript:LoadLink(91," & Chr(34) & Trim(sURLDescr) & Chr(34) & ")"
            '        Else
            '            strValue1 = Replace(sURLDescr, "##USER##", Chr(34) & CommonFxn.User.ID & Chr(34))
            '            sURLDescr = Replace(strValue1, "##SUPPLIER##", Chr(34) & Trim(CommonFxn.SystemValues.Item("SupplierURL")) & Chr(34))
            '        End If


            '        HttpContext.Current.Response.Write("<td nowrap width='1%' align='center' valign='middle' " & _
            '            " onclick='" & Replace(strValue1, "'", "&#39;") & "' " & _
            '            " style='Font-Size: 9px; cursor:pointer' class='silver GroupBorderLeft GroupBorderRight GroupBorderBottom questext Italic'>")
            '        HttpContext.Current.Response.Write("&nbsp;" & Replace(Trim(dtLinks.Rows(intLoop).Item("CaptionName")), "'", "&#39;") & "&nbsp;")

            '        'strValue = "&nbsp;<a href='" & Replace(strValue1, "'", "&#39;") & "' " _
            '        '    & " class='Questext Italic' style='Font-Size: 9px'>" _
            '        '    & Replace(Trim(dtLinks.Rows(intLoop).Item("CaptionName")), "'", "&#39;") & "</a>&nbsp;"

            '        'HttpContext.Current.Response.Write("<td nowrap width='1%' align='center' valign='middle' " _
            '        '    & " style='cursor:pointer' class='silver GroupBorderLeft GroupBorderRight GroupBorderBottom'>")
            '        'HttpContext.Current.Response.Write(strValue)
            '        HttpContext.Current.Response.Write("</td>")
            '    Next
            '    HttpContext.Current.Response.Write("<td width='" & (100 - dtLinks.Rows.Count - dtLinks.Rows.Count + 1) & "%' " _
            '        & " align='right' valign='middle' class='white'>&nbsp;</td>")
            '    HttpContext.Current.Response.Write("</tr>")
            '    HttpContext.Current.Response.Write("</table>")
            'Else : HttpContext.Current.Response.Write("&nbsp;")
            'End If
            'HttpContext.Current.Response.Write("</td>")
            '' -------------------------------------------------------

            '' -- Format Center Bottom - Dashboard Layout ------------
            'HttpContext.Current.Response.Write("<td width='40%' align='right' valign='top' class='GroupBorderTop'>")
            'If FormConfigOption And Val(CommonFxn.SystemValues.Item("Version")) > 2 And Trim(CommonFxn.User.ModuleID) = "" Then
            '    HttpContext.Current.Response.Write("<table width='100%' border='0' cellpadding='0' cellspacing='0'>")
            '    HttpContext.Current.Response.Write("<tr height='22px'>")
            '    HttpContext.Current.Response.Write("<td width='49%' align='right' valign='middle' class='white'>&nbsp;</td>")


            '    HttpContext.Current.Response.Write("<td nowrap width='2%' align='center' valign='middle' " & _
            '        " onclick='javascript:ChangeDashboardView(" & IIf(CommonFxn.User.DashboardView > 0, "0", "1") & ")' " & _
            '        " style='Font-Size: 9px; cursor:pointer' class='silver GroupBorderLeft GroupBorderRight GroupBorderBottom questext Italic'>")
            '    HttpContext.Current.Response.Write("&nbsp;Switch to " & IIf(CommonFxn.User.DashboardView > 0, "Advance View", "Modular View") & "&nbsp;")
            '    HttpContext.Current.Response.Write("</td>")

            '    HttpContext.Current.Response.Write("<td width='49%' align='right' valign='middle' class='white'>&nbsp;</td>")
            '    HttpContext.Current.Response.Write("</tr>")
            '    HttpContext.Current.Response.Write("</table>")
            'Else : HttpContext.Current.Response.Write("&nbsp;")
            'End If
            'HttpContext.Current.Response.Write("</td>")
            '' -------------------------------------------------------

            '' -- Format Right Bottom - Form Config ------------------
            'HttpContext.Current.Response.Write("<td width='30%' align='right' valign='top' class='GroupBorderTop'>")
            'If FormConfigOption And Trim(CommonFxn.User.ModuleID) = "" Then
            '    HttpContext.Current.Response.Write("<table width='100%' border='0' cellpadding='0' cellspacing='0'>")
            '    HttpContext.Current.Response.Write("<tr height='22px'>")
            '    HttpContext.Current.Response.Write("<td width='96%' align='right' valign='middle' class='white'>")

            '    HttpContext.Current.Response.Write("<td id='ancUser' name='ancUser' " _
            '                         & " style='cursor:pointer; Font-Size: 9px' onclick='javascript:OpenFormParamEx(" & Chr(34) & "Reports/LoggedInUserReport.aspx" & Chr(34) & ", " & Chr(34) & "" & Chr(34) & ", " & Chr(34) & "" & Chr(34) & ", " & Chr(34) & "" & Chr(34) & ")' " _
            '                         & " width='1%' align='right' valign='middle' class='silver GroupBorderLeft GroupBorderRight GroupBorderBottom'>")
            '    HttpContext.Current.Response.Write("&nbsp;User&nbsp;")
            '    HttpContext.Current.Response.Write("</td>")

            '    HttpContext.Current.Response.Write("<td id='ancRestoreFormContent' name='ancRestoreFormContent' " _
            '         & " style='cursor:pointer; Font-Size: 9px; visibility: " & IIf(RestoreVisibility, "", "hidden") & "' " _
            '         & " onclick='javascript:RestoreFormContent()' " _
            '         & " width='1%' align='right' valign='middle' class='silver GroupBorderLeft GroupBorderRight GroupBorderBottom'>")
            '    HttpContext.Current.Response.Write("&nbsp;Restore&nbsp;")
            '    HttpContext.Current.Response.Write("<input type='hidden' id='hdRestoreFormContentPostAction' name='hdRestoreFormContentPostAction' value='' />")
            '    HttpContext.Current.Response.Write("<input type='button' id='btnRestoreFormContentPostAction' name='btnRestoreFormContentPostAction' value='' onclick='javascript:RestoreFormContentPostAction()' style='display:none' />")
            '    HttpContext.Current.Response.Write("</td>")

            '    HttpContext.Current.Response.Write("<td width='1%' align='right' valign='middle' class='white'>&nbsp;</td>")
            '    If ShuffleVisibility And FormConfigOption And Val(CommonFxn.SystemValues.Item("Version")) > 2 And CommonFxn.User.DashboardView < 1 Then
            '        HttpContext.Current.Response.Write("<td width='1%' align='right' valign='middle' " _
            '         & " style='cursor:pointer; Font-Size: 9px; visibility: " & IIf(ShuffleVisibility, "", "hidden") & "' " _
            '         & " onclick='javascript:ShuffleFormContent(" & Chr(34) & "CS" & Chr(34) & ")' " _
            '         & " width='1%' align='right' valign='middle' class='silver GroupBorderLeft GroupBorderRight GroupBorderBottom'>")
            '        HttpContext.Current.Response.Write("&nbsp;Shuffle&nbsp;</td>")
            '    End If
            '    HttpContext.Current.Response.Write("</tr>")
            '    HttpContext.Current.Response.Write("</table>")
            'Else : HttpContext.Current.Response.Write("&nbsp;")
            'End If
            'HttpContext.Current.Response.Write("</td>")
            '' -------------------------------------------------------

            'HttpContext.Current.Response.Write("</tr>")
            '' =====================================================================================

            HttpContext.Current.Response.Write("</table>")
            If intColumnCount > 0 Then HttpContext.Current.Response.Write("</td></tr>")
        End Sub
#End Region

#Region " Get Navigation Setting Data "
        Public Function GetNavConfigData(ByVal MainID As String, Optional ByVal SubID As String = "") As DataTable
            ' -- Load Configuration Details -------------------------------------------------------
            Dim strNAVSQL As String
            Dim dsNav As DataSet
            strNAVSQL = " Select SubID, " & _
                " CaptionName = (Case When CanChangeCaption > 0 And lTrim(rTrim(ISNULL(urSubDescr,''))) <> '' Then urSubDescr Else SubDescr End), " & _
                " URLDescr = (Case When CanChangeURL > 0 And lTrim(rTrim(ISNULL(urForm,''))) <> '' Then urForm Else Form End), " & _
                " IsURLChanged = (Case When CanChangeURL > 0 And lTrim(rTrim(ISNULL(urForm,''))) <> '' Then 1 Else 0 End), " & _
                " AddOnInfo = (Case When lTrim(rTrim(ISNULL(urAddOnInfo,''))) <> '' Then urAddOnInfo Else AddOnInfo End), " & _
                " IsInfoChanged = (Case When lTrim(rTrim(ISNULL(urAddOnInfo,''))) <> '' Then 1 Else 0 End) " & _
                " From (" & GetNavConfigView() & ") v " & _
                " Where MainID = '" & MainID & "' "
            If Trim(SubID) <> "" Then strNAVSQL &= " And SubID = '" & SubID & "' "
            If CommonFxn.User.LoggedIn Then
                strNAVSQL &= " And IsApplicableIfLoggedIn = 1 And ShowIfLoggedIn = 1 "
            Else
                strNAVSQL &= " And IsApplicableIfNotLoggedIn = 1 And ShowIfNotLoggedIn = 1 "
            End If
            strNAVSQL &= " Order by SubID "
            dsNav = CommonFxn.GetData(strNAVSQL)
            GetNavConfigData = dsNav.Tables(0)
            ' -------------------------------------------------------------------------------------
        End Function
        Public Function GetNavConfigView() As String
            ' -- Load Configuration Details -------------------------------------------------------
            GetNavConfigView = " Select sys.MainID, sys.SubID, sys.SubDescr, sys.Form, sys.AddOnInfo, " & _
                " Convert(int,sys.numVal1/10) As CanChangeCaption, (sys.numVal1-(Convert(int,sys.numVal1/10)*10)) As CanChangeURL, " & _
                " Convert(int,sys.numVal2/10) As IsApplicableIfLoggedIn, " & _
                " (sys.numVal2-(Convert(int,sys.numVal2/10)*10)) As IsApplicableIfNotLoggedIn, " & _
                " " & _
                " ISNULL(ur.SubDescr,sys.SubDescr) As urSubDescr, ISNULL(ur.Form,'') As urForm, " & _
                " ISNULL(ur.AddOnInfo,'') As urAddOnInfo, " & _
                " Convert(int,ISNULL(ur.numVal2,sys.numVal2)/10) As ShowIfLoggedIn, " & _
                " (ISNULL(ur.numVal2,sys.numVal2)-(Convert(int,ISNULL(ur.numVal2,sys.numVal2)/10)*10)) As ShowIfNotLoggedIn " & _
                " " & _
                " From sysData22 sys " & _
                " Left Join userData22 ur on ur.GenID = sys.GenID And ur.MainID = sys.MainID And ur.SubID = sys.SubID " & _
                " Where sys.GenID = '21' And sys.MainID > 0 "
            ' -------------------------------------------------------------------------------------
        End Function
#End Region

#Region " Get Modular Data "
        Public Function GetModularData() As DataSet
            Dim strQry As String
            strQry = " Select SysNav0.ModuleID, SysNav0.ModuleName as ModuleDs, Min(SysNav0.SeqNo) As ModuleSeq, " & _
               " /* SUM(dbo.GetCommunityAccessRight(sysNav2.OptionID)) As IsFeature, SysNav0.BGColor, SysNav0.ForeColor, */ " & _
               "        SysNav0.BGColor, SysNav0.ForeColor, SUM(dbo.GetUserAccessRight(sysNav2.OptionID, '" & CommonFxn.User.ID & "')) As IsRight,  " & _
               "                MAX(dbo.GetUserAccessRight(sysNav0.OptionID, '" & CommonFxn.User.ID & "')) As IsModuleRight, ISNULL(ImgInfo,'') As ImgInfo" & _
               " From sysNav2 " & _
               " Inner Join SysNav1 on SysNav1.ModuleID = SysNav2.ModuleID And SysNav1.ObjID = SysNav2.ObjID " & _
               " Inner Join SysNav0 on SysNav0.ModuleID = SysNav1.ModuleID " & _
               " Where SysNav0.recEnable = 1 And SysNav1.recEnable = 1 And SysNav2.recEnable = 1 And SysNav0.IsModule = 1 And ISNULL(sysNav2.URL,'') <> '' " & _
               " Group By sysNav0.ModuleID, ModuleName, SysNav0.BGColor, SysNav0.ForeColor, sysNav0.OptionID, ISNULL(ImgInfo,'') " & _
               " Having SUM(dbo.GetCommunityAccessRight(sysNav2.OptionID)) > 0 and dbo.GetCommunityAccessRight(sysNav0.OptionID) > 0 " & _
               " Order by ModuleSeq, sysNav0.ModuleID, ModuleName "
            GetModularData = CommonFxn.GetData(strQry)
        End Function
#End Region

        Public Function BuildAttentionCountQuery() As String
            Dim strQuery As String
            ' --- Load Attention Count -----------------------------------
            strQuery = " Select distinct sys.ContentID, ISNULL(ur.ShowNoShow,ISNULL(DefUr.ShowNoShow,sys.ShowNoShow)) As ShowNoShow, " & _
                " ISNULL(ur.SeqNo,ISNULL(DefUr.SeqNo,sys.SeqNo)) As SeqNo, sys.ContentType, " & _
                " atVal.UserID, atVal.Icon, atVal.Html, atVal.AttnValues, atVal.Message, atVal.URL, atVal.Image, " & _
                " DateDiff(d, DateAdd(ss," & CommonFxn.User.TimeDiff & ",atVal.recDt), getdate() ) recDayDiff, atVal.recDt " & _
                " From sysFormConfig sys " & _
                " Inner Join userRight ua on ua.OptionID = sys.OptionID And ua.UserID = '" & CommonFxn.User.ID & "' " & _
                " Inner Join OptionTable opt on opt.OptionID = sys.OptionID " & _
                " Left Join userFormConfig DefUr on DefUr.FormID = sys.FormID And DefUr.ContentID = sys.ContentID And DefUr.pUserID is null " & _
                " Left Join userFormConfig ur on ur.FormID = sys.FormID And ur.ContentID = sys.ContentID And ur.pUserID = '" & CommonFxn.User.ID & "' " & _
                " Inner Join DashboardAttention atVal on atVal.FormID = sys.FormID And atVal.ContentID = sys.ContentID " & _
                " 			And ( (sys.ContentType = 0 And ISNULL(atVal.UserID,'') = '" & CommonFxn.User.ID & "') " & _
                " 					Or (sys.ContentType = 1 And atVal.UserID is null) ) " & _
                " Where sys.FormID = 'DASHBOARDATTENTION' And ISNULL(ur.ShowNoShow,ISNULL(DefUr.ShowNoShow,sys.ShowNoShow)) > 0 " & _
                "       And (ISNULL(ur.ShowNoShow,ISNULL(DefUr.ShowNoShow,sys.ShowNoShow)) > 1 Or atVal.AttnValues > 0) " & _
                "       /* And " & IIf(Trim(CommonFxn.SystemValues.Item("FeatureList")) = "", "1=2", "opt.OptionID in (" & Trim(CommonFxn.SystemValues.Item("FeatureList")) & ") ") & " */ " & _
                "       /* And dbo.fnBitAndOperator(opt.ModuleAccess,'" & Trim(CommonFxn.SystemValues.Item("ModuleList")) & "') > 0 */ " & _
                " Order by SeqNo, sys.ContentID "

            Return strQuery
        End Function

        Public Function BuildAlertNExceptionQuery() As String
            Dim RepFxn As New ReportFxn(CommonFxn)
            Dim strQry, strQry1, strSysQry As String
            ' == Load Data ============================================================================================
            strQry = RepFxn.BuildExceptionsQuery()
            strQry1 = RepFxn.BuildExceptionsQuery("1")
            strSysQry = RepFxn.BuildSysExceptionsQuery("1")
            'strQry = " Select sys.SeqNo, tbl.ActivityTypeID, tbl.ActivityTypeDescr, tbl.ActivityID, " & _
            '    " gdActivity.MainDescr As ActivityDescr, tbl.ExceptionType, Count(*) As ExceptionCount " & _
            '    " From (" & strQry & ") tbl " & _
            '    " inner join GenMst gdActivity on gdActivity.pGenRowID = tbl.ActivityID " & _
            '    " inner join sysAlertConfig sys on sys.AlertType = tbl.ActivityTypeID And sys.ActivityGenID = tbl.ActivityID " & _
            '    " Group by tbl.ActivityTypeID, tbl.ActivityTypeDescr, sys.SeqNo, tbl.ActivityID, gdActivity.MainDescr, tbl.ExceptionType " & _
            '    " Order by tbl.ActivityTypeID, tbl.ActivityTypeDescr, sys.SeqNo, tbl.ActivityID, gdActivity.MainDescr, tbl.ExceptionType "
            strQry = " Select sys.SeqNo, tbl.ActivityTypeID, tbl.ActivityTypeDescr, tbl.ActivityID, ISNULL(tbl.SubActivityID,'') As SubActivityID, " & _
                " ActivityDescr = lTrim(rTrim(gdActivity.MainDescr)) + (Case ISNULL(gdSubAct.SubDescr,'') When '' Then '' Else ' - '+ISNULL(gdSubAct.SubDescr,'') End), " & _
                " gdActivity.MainDescr As ActivityDs, ISNULL(gdSubAct.SubDescr,'') As SubActivityDs, " & _
                " ISNULL(gdSubAct.MainID,'') As SubActMainID, tbl.ExceptionType, Count(*) As ExceptionCount " & _
                " From (" & strQry & ") tbl " & _
                " inner join GenMst gdActivity on gdActivity.pGenRowID = tbl.ActivityID " & _
                " inner join sysAlertConfig sys on sys.AlertType = tbl.ActivityTypeID And sys.ActivityGenID = tbl.ActivityID And ISNULL(sys.ActivityHCID,'') = ISNULL(tbl.SubActivityID,'') " & _
                " Left join sysData22 gdSubAct on gdSubAct.GenID = '46' And Convert(int,gdSubAct.MainID) = gdActivity.numVal3 And gdSubAct.SubID = tbl.SubActivityID " & _
                " Group by tbl.ActivityTypeID, tbl.ActivityTypeDescr, gdActivity.MainDescr, ISNULL(gdSubAct.SubDescr,''), " & _
                "       sys.SeqNo, tbl.ActivityID, tbl.SubActivityID, ISNULL(gdSubAct.MainID,''), tbl.ExceptionType, " & _
                "       lTrim(rTrim(gdActivity.MainDescr)) + (Case ISNULL(gdSubAct.SubDescr,'') When '' Then '' Else ' - '+ISNULL(gdSubAct.SubDescr,'') End) "

            strQry &= "Union Select sys.SeqNo, tbl.ActivityTypeID, tbl.ActivityTypeDescr, tbl.ActivityID, ISNULL(tbl.SubActivityID,'') As SubActivityID, " & _
              " ActivityDescr = lTrim(rTrim(gdActivity.MainDescr)) + (Case ISNULL(gdSubAct.SubDescr,'') When '' Then '' Else ' - '+ISNULL(gdSubAct.SubDescr,'') End), " & _
              " gdActivity.MainDescr As ActivityDs, ISNULL(gdSubAct.SubDescr,'') As SubActivityDs, " & _
              " ISNULL(gdSubAct.MainID,'') As SubActMainID, tbl.ExceptionType, Count(*) As ExceptionCount " & _
              " From (" & strQry1 & ") tbl " & _
              " inner join GenMst gdActivity on gdActivity.pGenRowID = tbl.ActivityID " & _
              " inner join sysAlertConfig sys on sys.AlertType = tbl.ActivityTypeID And sys.ActivityGenID = tbl.ActivityID And ISNULL(sys.ActivityHCID,'') = ISNULL(tbl.SubActivityID,'') " & _
              " Left join sysData22 gdSubAct on gdSubAct.GenID = '46' And Convert(int,gdSubAct.MainID) = gdActivity.numVal3 And gdSubAct.SubID = tbl.SubActivityID " & _
              " Group by tbl.ActivityTypeID, tbl.ActivityTypeDescr, gdActivity.MainDescr, ISNULL(gdSubAct.SubDescr,''), " & _
              "       sys.SeqNo, tbl.ActivityID, tbl.SubActivityID, ISNULL(gdSubAct.MainID,''), tbl.ExceptionType, " & _
              "       lTrim(rTrim(gdActivity.MainDescr)) + (Case ISNULL(gdSubAct.SubDescr,'') When '' Then '' Else ' - '+ISNULL(gdSubAct.SubDescr,'') End) "

            strQry &= "Union Select '1' SeqNo, tbl.ActivityTypeID, tbl.ActivityTypeDescr, tbl.ActivityID, ISNULL(tbl.SubActivityID,'') As SubActivityID, " & _
                " sysA.MainDescr ActivityDescr , " & _
                " sysA.MainDescr As ActivityDs, ISNULL(sysA.Abbrv,'') As SubActivityDs, " & _
                " '' As SubActMainID, tbl.ExceptionType, Count(*) As ExceptionCount  " & _
                "  from (" & strSysQry & ") tbl Inner Join sysAlertActivity sysA on lTRim(Rtrim(sysA.mainID))=lTRim(Rtrim(tbl.ActivityiD)) " & _
                " Group By tbl.ActivityTypeID, tbl.ActivityTypeDescr, tbl.ActivityID, ISNULL(tbl.SubActivityID,''), " & _
                " sysA.MainDescr , sysA.MainDescr, ISNULL(sysA.Abbrv,''),  tbl.ExceptionType " & _
                " Order by tbl.ActivityTypeID, tbl.ActivityTypeDescr, sys.SeqNo, tbl.ActivityID, ActivityDescr, tbl.ExceptionType "
            Return strQry
        End Function


        Public Sub LogmeOUT(ByVal IsLogout As Boolean)

            ' -- Remove User Detail From Application --------------------
            CommonFxn.UserSession_Set(7)
            ' -----------------------------------------------------------

            If Not IsLogout Then Exit Sub
            ' -----------------------------------------------------------

            ' -- Re-Initialize User Object ------------------------------
            CommonFxn.ReInitUser()
            ' -----------------------------------------------------------

            ' -- Set Application Value ----------------------------------
            HttpContext.Current.Session("CommonFxn") = CommonFxn
            HttpContext.Current.Session("UserLoggedIn") = False
            ' -----------------------------------------------------------
            HttpContext.Current.Session.Abandon()

            HttpContext.Current.Server.Transfer(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebLogin))
        End Sub
#End Region

#Region " User Selection "
        Public Function LoadUserSelection(ByVal strUSID As String, Optional ByRef strUSParamText As String = "", Optional ByRef strUSMoreCriteria As String = "", Optional ByVal strUSUserID As String = "") As String
            Dim strUSQry As String
            Dim dsUS As DataSet
            If Trim(strUSUserID) = "" Then strUSUserID = CommonFxn.User.ID
            strUSQry = "Select ParamInfo, ParamText, MoreCriteria From UserSelectionConfig " & _
                    " Where RepID = '" & strUSID & "' And UserID  = '" & strUSUserID & "' "
            dsUS = CommonFxn.GetData(strUSQry)

            If dsUS.Tables(0).Rows.Count < 1 Then Return ""
            LoadUserSelection = dsUS.Tables(0).Rows(0).Item("ParamInfo")
            strUSParamText = dsUS.Tables(0).Rows(0).Item("ParamText")
            strUSMoreCriteria = dsUS.Tables(0).Rows(0).Item("MoreCriteria")
        End Function
        Public Function SaveUserSelection(ByVal strUSID As String, Optional ByVal strJsParamInfo As String = "", Optional ByVal strUSParamText As String = "", Optional ByVal strUSMoreCriteria As String = "") As Boolean
            Dim strUSQry As String
            Dim dsUS As DataSet
            CommonFxn = HttpContext.Current.Session("CommonFxn")

            strUSQry = "Select ParamInfo, ParamText, MoreCriteria From UserSelectionConfig " & _
                    " Where RepID = '" & strUSID & "' And UserID  = '" & CommonFxn.User.ID & "' "
            dsUS = CommonFxn.GetData(strUSQry)
            If dsUS.Tables(0).Rows.Count < 1 Then
                strUSQry = "Insert into UserSelectionConfig ( RepID, UserID, ParamInfo, ParamText, MoreCriteria ) " & _
                    " Values ( '" & strUSID & "', '" & CommonFxn.User.ID & "', " & _
                    " '" & Replace(strJsParamInfo, "'", "''") & "', " & _
                    " '" & Replace(strUSParamText, "'", "''") & "', " & _
                    " '" & Replace(strUSMoreCriteria, "'", "''") & "' ) "
            Else
                strUSQry = "Update UserSelectionConfig set " & _
                    " ParamInfo = '" & Replace(strJsParamInfo, "'", "''") & "', " & _
                    " ParamText = '" & Replace(strUSParamText, "'", "''") & "', " & _
                    " MoreCriteria = '" & Replace(strUSMoreCriteria, "'", "''") & "', " & _
                    " recDt = getdate() " & _
                    " Where RepID = '" & strUSID & "' And UserID  = '" & CommonFxn.User.ID & "' "
            End If
            If CommonFxn.ExecuteQuery(strUSQry) < 0 Then Return False

            Return True
        End Function

#End Region

#Region " Report Sub-system "
        Public Function DisplayReportSubSystem(Optional ByVal strSearch As String = "", Optional ByVal strUserID As String = "", Optional ByVal intContactType As Int16 = -1) As String
            Dim intLoop, iRowCount As Integer
            Dim strQry, strAnchor, strResponseString, strRepGroupID, strRepGroupName As String
            Dim blnReportGroupPrint As Boolean
            Dim ds As DataSet

            If Trim(strUserID) = "" Then strUserID = CommonFxn.User.ID
            If intContactType < 0 Then intContactType = CommonFxn.User.ContactType

            strQry = "SELECT USR.RepID, USR.pRowID, USR.pRowID As URepID, USR.OptionID, " & _
                    " USR.recDT, USR.userDtFormat, USR.RepName, USR.ReportString,IsNull(USR.ReportText,'') As ReportText, " & _
                    " ISNULL(USR.ReportGroupID,'') As ReportGroupID, ISNULL(gm.MainDescr,'') As ReportGroupName, " & _
                    " IsNulL(USR.MoreCriteria,'') As MoreCriteria, ISNULL(USR.ReportFooter,'') As ReportFooter " & _
                    " FROM UserReports USR  " & _
                    " LEFT JOIN GenMst gm on gm.pGenRowID = USR.ReportGroupID " & _
                    " WHERE USR.recEnable= 1  "
            strQry &= " AND USR.pRowID IN (SELECT vw.URepID " & _
                "               FROM vwUserReportOnDemand vw " & _
                "               WHERE vw.URepID = USR.pRowID AND vw.ContactType = " & intContactType & " " & _
                "                   AND vw.UserID = '" & strUserID & "'" & _
                "               )"

            'strQry &= "           AND ( Convert(int,Substring(USR.AllUsers," & (intContactType + 1) & ",1)) > 0 " & _
            '        "                       Or USR.pRowID in (Select USD.URepID From UserReportOnDemand USD " & _
            '        "                                               Where USR.pRowID = USD.URepID /* And USD.ShownType = 1 */ " & _
            '        "                                               And USD.userID ='" & strUserID & "') " & _
            '        "               ) "

            If Trim(strSearch) <> "" Then
                strQry &= " AND (USR.RepName Like '" & Replace(Trim(strSearch), "'", "''") & "%' " & _
                                " OR gm.MainDescr Like '%" & Replace(Trim(strSearch), "'", "''") & "%' ) "
            End If
            strQry &= " ORDER BY ISNULL(gm.numVal1,0), ISNULL(gm.MainDescr,''), USR.RepName "
            ds = CommonFxn.GetData(strQry)

            strResponseString = "&nbsp;-&nbsp;None&nbsp;-&nbsp;"
            If IsNothing(ds) Then Return strResponseString
            If ds.Tables(0).Rows.Count < 1 Then Return strResponseString

            strResponseString = ""
            strResponseString &= "<table cellspacing='0' cellpadding='1' width='100%' border='0'>"
            strResponseString &= "<tr><td colspan='2' class='silver BorderTopWhite BorderRightWhite questext2 Bold XXSmall' align='left' valign='middle'>&nbsp;Report Name&nbsp;</td></tr>"

            intLoop = 0
            While intLoop < ds.Tables(0).Rows.Count
                strRepGroupID = Trim(ds.Tables(0).Rows(intLoop).Item("ReportGroupID"))
                strRepGroupName = Trim(ds.Tables(0).Rows(intLoop).Item("ReportGroupName"))
                iRowCount = 0 : blnReportGroupPrint = False
                Do While intLoop < ds.Tables(0).Rows.Count AndAlso strRepGroupID = Trim(ds.Tables(0).Rows(intLoop).Item("ReportGroupID"))
                    ' ---- Print Report Group  -----------------------------------------------
                    If strRepGroupID <> "" AndAlso Not blnReportGroupPrint Then
                        iRowCount = 0
                        strResponseString &= "<tr>"
                        strResponseString &= "<td width='1%' align='left' valign='top' class='BorderLeft BorderBottom questext2 Bold'>"
                        strResponseString &= "<img style='cursor: pointer; max-width:none;' alt='' " & _
                               " onclick='ShowTreeByID(" & Chr(34) & "ReportSubSystem_" & strRepGroupID & Chr(34) & ")' " & _
                               " src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & _
                                        "/sysImages/plus.gif' " & _
                               " name='exImgReportSubSystem_" & strRepGroupID & "' id='exImgReportSubSystem_" & strRepGroupID & "' />"
                        strResponseString &= "</td>"

                        strResponseString &= "<td width='99%' align='left' valign='top' class='BorderRight BorderBottom questext2 Bold'>"
                        strResponseString &= "&nbsp;<a id='anctblReportSubSystem_" & strRepGroupID & "' name='anctblReportSubSystem_" & strRepGroupID & "' " & _
                            " href='javascript:ShowTreeByID(" & Chr(34) & "ReportSubSystem_" & strRepGroupID & Chr(34) & ")' " & _
                            " class='questions Bold SmallCaps'>" & strRepGroupName & "</a>"
                        strResponseString &= "</td>"
                        strResponseString &= "</tr>"
                        blnReportGroupPrint = True
                    End If
                    ' -------------------------------------------------------------------------

                    ' --- Print Report Name ---------------------------------------------------
                    strResponseString &= "<tr id='exReportSubSystem_" & strRepGroupID & "_" & iRowCount & "' name='exReportSubSystem_" & strRepGroupID & "_" & iRowCount & "' style='display: " & IIf(strRepGroupID <> "", "none", "") & ";' >"
                    strAnchor = "javascript:ReportSubSystem_OpenReport(" & Chr(34) & Trim(ds.Tables(0).Rows(intLoop).Item("RepID")) & Chr(34) & ", " _
                        & " " & Chr(34) & FixURL(Trim(ds.Tables(0).Rows(intLoop).Item("ReportString")), False) & Chr(34) & ", " _
                        & " " & Chr(34) & Trim(ds.Tables(0).Rows(intLoop).Item("MoreCriteria")) & Chr(34) & ", " _
                        & " " & Chr(34) & FixURL(Trim(ds.Tables(0).Rows(intLoop).Item("ReportText")), False) & Chr(34) & ", " _
                        & " " & Chr(34) & FixURL(Trim(ds.Tables(0).Rows(intLoop).Item("ReportFooter")), False) & Chr(34) & ", " _
                        & " " & Chr(34) & Trim(ds.Tables(0).Rows(intLoop).Item("URepID")) & Chr(34) & ", " _
                        & " " & Chr(34) & Trim(ds.Tables(0).Rows(intLoop).Item("OptionID")) & Chr(34) & ")"

                    If strRepGroupID <> "" Then strResponseString &= "<td width='1%' align='left' valign='top' class='BorderLeft BorderBottom questions'>&nbsp;&nbsp;&nbsp;</td>"
                    strResponseString &= "<td colspan='" & IIf(strRepGroupID <> "", 1, 2) & "' align='left' valign='top' " _
                        & "  style='cursor: pointer' onclick='" & strAnchor & "' class='" & IIf(strRepGroupID <> "", "", "BorderLeft") & " BorderRight BorderBottom questions'>"
                    '' strResponseString &= "<a class='questions' href='" & strAnchor & "'>&nbsp;" & ds.Tables(0).Rows(intLoop).Item("RepName") & " </a>"
                    strResponseString &= "&nbsp;" & ds.Tables(0).Rows(intLoop).Item("RepName") & "&nbsp;</td></tr>"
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

#Region " Shortcut Menu "
        Public Function LoadShortcutMenu(ByVal strLoggedUserID As String, Optional ByVal strMenuUserID As String = "") As DataTable
            Dim strQry, strUserQry As String
            Dim ds0 As DataSet
            ' -- Build User Rights ------------------------------------------- 
            strUserQry = ""
            ' If User has rights
            If Trim(strLoggedUserID) <> "" Then
                strUserQry &= " And Substring(Opt.OptionID,1,6) " & _
                    " 	in (Select Substring(ur.OptionID,1,6) From UserRight ur " & _
                    " 		    Where UserID = '" & Trim(strLoggedUserID) & "' And Substring(ur.OptionID,1,6) = Substring(Opt.OptionID,1,6) " & _
                    "       ) "
            End If

            ' If User has Priviledge
            If CommonFxn.User.ContactType = 2 Then
                strUserQry &= " And opt.Priviledge in (2,3) "
            ElseIf CommonFxn.User.ContactType = 1 Then
                strUserQry &= " And opt.Priviledge in (1,3) "
            End If
            ' ----------------------------------------------------------------

            ' -- Load Selected Options ---------------------------------------
            strQry = " Select mnu.OptionID, mnu.OptionName, mnu.MenuID, Opt.ParentID, " & _
                " opt.FormName, opt.Param, opt.ApplicationCode, opt.OpenMode, " & _
                " 1 As LevelID, us.SeqNo " & _
                " From sysMenu mnu " & _
                " Inner Join OptionTable opt on opt.OptionID = mnu.OptionID " & _
                " Inner Join UserShortcuts us on us.UserID " & IIf(Trim(strMenuUserID) = "", "is null", " = '" & strMenuUserID & "'") & " " & _
                "               And us.OptionID = Opt.OptionID " & _
                " Where Opt.Applicability in ('L', 'M', 'R') And Opt.FormName <> '' " & _
                "	 " & strUserQry & " And " & IIf(Trim(CommonFxn.SystemValues.Item("FeatureList")) = "", "1=2", "Opt.OptionID in (" & Trim(CommonFxn.SystemValues.Item("FeatureList")) & ") ") & " " & _
                "    And dbo.fnBitAndOperator(opt.ModuleAccess,'" & Trim(CommonFxn.SystemValues.Item("ModuleList")) & "') > 0 " & _
                "                   UNION                           " & _
                " Select ISNULL(us.OptionID,'') As OptionID, us.OptionName, '' As MenuID, '' As ParentID, " & _
                " '' As FormName, '' As Param, '' As ApplicationCode, 0 As OpenMode, " & _
                " 1 As LevelID, us.SeqNo " & _
                " From UserShortcuts us where us.UserID " & IIf(Trim(strMenuUserID) = "", "is null", " = '" & strMenuUserID & "'") & " " & _
                "               And us.OptionID is null "
            ' ----------------------------------------------------------------

            ' -- Load Additional Dashboards ----------------------------------
            If InStr(Trim(CommonFxn.SystemValues.Item("FeatureList")), "301002000'") > 0 Then
                strQry &= " UNION Select '' As OptionID, '<HR>' OptionName, '' As MenuID, '' As ParentID, " & _
                    " '' As FormName, '' As Param, '' As ApplicationCode, 0 As OpenMode, 1 As LevelID, 10000 As SeqNo "
                strQry &= " UNION Select opt.OptionID, opt.OptionName, opt.OptionID + '|DB' As MenuID, " & _
                    "       opt.ParentID,  opt.FormName, " & _
                    "       opt.Param, opt.ApplicationCode, opt.OpenMode,  1 As LevelID, 10001 As SeqNo " & _
                    " FROM OptionTable opt " & _
                    " Where opt.OptionID = '301002000' " & strUserQry & " "
                'strQry &= " UNION Select opt.OptionID, db.ScreenDescr As OptionName, opt.OptionID + '|' + db.ScreenID As MenuID, " & _
                '    "       opt.OptionID As ParentID,  Replace(opt.FormName,'&ScreenID=','&ScreenID=' + db.ScreenID + '&') As FormName, " & _
                '    "       opt.Param, opt.ApplicationCode, opt.OpenMode,  1 As LevelID, 10001 + CONVERT(int, Substring(db.ScreenID,5,6))  As SeqNo " & _
                '    " FROM OptionTable opt " & _
                '    " CROSS Join (Select DISTINCT ScreenID, ScreenDescr from AddDashboardConfig Where recEnable = 1) db " & _
                '    " Where opt.OptionID = '301002000' " & strUserQry & " "
            End If
            ' ----------------------------------------------------------------

            strQry &= " ORDER BY us.SeqNo "
            ds0 = CommonFxn.GetData(strQry)
            Return ds0.Tables(0)
        End Function
        Public Function CreateShortcuts() As Boolean
            Dim strQry As String
            Dim intLoop, intSeqNo, intSegmentCount As Integer
            Dim blnPutLineBelow As Boolean
            Dim dt As DataTable
            Dim ds0 As DataSet

            If CommonFxn.ExecuteQuery("Begin Tran") < 0 Then
                ExMessageString = "DB connectivity failed!"
                Return False
            End If

            ' -- Delete Community's Shortcuts --------------------------------
            If Not DeleteShortcuts("") Then
                CommonFxn.ExecuteQuery("RollBack Tran")
                ExMessageString = "Could not reset Shortcut Menu."
                Return False
            End If
            ' ----------------------------------------------------------------

            ' -- Load Default Shortcuts -------------------------------------- 
            strQry = " Select mnu.OptionID, mnu.OptionName, mnu.MenuID, mnu.ParentID, opt.ApplicationCode " & _
                " From sysMenu mnu " & _
                " Inner Join OptionTable opt on opt.OptionID = mnu.OptionID " & _
                " Where Opt.Applicability in ('L') And Opt.FormName <> '' " & _
                "	    And " & IIf(Trim(CommonFxn.SystemValues.Item("FeatureList")) = "", "1=2", "Opt.OptionID in (" & Trim(CommonFxn.SystemValues.Item("FeatureList")) & ") ") & " " & _
                "       And dbo.fnBitAndOperator(opt.ModuleAccess,'" & Trim(CommonFxn.SystemValues.Item("ModuleList")) & "') > 0 " & _
                " ORDER BY Opt.ParentID, Opt.OptionID, mnu.MenuID, mnu.OptionID, mnu.ParentID "
            ds0 = CommonFxn.GetData(strQry)
            dt = ds0.Tables(0)
            ' ----------------------------------------------------------------

            ' -- Generate Default Shortcuts ----------------------------------
            intSeqNo = 1 : intSegmentCount = 0
            For intLoop = 0 To dt.Rows.Count - 1
                If intLoop = dt.Rows.Count - 1 Then
                    blnPutLineBelow = False
                Else
                    blnPutLineBelow = intSegmentCount > 1 And Trim(dt.Rows(intLoop).Item("ApplicationCode")) <> Trim(dt.Rows(intLoop + 1).Item("ApplicationCode"))
                End If
                intSegmentCount = IIf(blnPutLineBelow, 0, intSegmentCount + 1)

                strQry = "Insert into UserShortcuts (UserID, OptionID, OptionName, SeqNo) " & _
                    " values ( null, '" & dt.Rows(intLoop).Item("OptionID") & "', " & _
                    " '" & Replace(dt.Rows(intLoop).Item("OptionName"), "'", "''") & "', " & _
                    " " & intSeqNo & ") "
                If CommonFxn.ExecuteQuery(strQry) < 0 Then
                    CommonFxn.ExecuteQuery("RollBack Tran")
                    ExMessageString = "Could not generate Shortcut Menu."
                    Return False
                End If
                intSeqNo += 1

                If blnPutLineBelow Then
                    strQry = "Insert into UserShortcuts (UserID, OptionID, OptionName, SeqNo) " & _
                        " values ( null, null, '<HR>', " & intSeqNo & ") "
                    If CommonFxn.ExecuteQuery(strQry) < 0 Then
                        CommonFxn.ExecuteQuery("RollBack Tran")
                        ExMessageString = "Could not insert seperator."
                        Return False
                    End If
                    intSeqNo += 1
                End If
            Next
            ' ----------------------------------------------------------------
            CommonFxn.ExecuteQuery("COMMIT TRAN")
            ExMessageString = "Shortcut Menu is generated using BuyerEase default settings"
            Return True
        End Function
        Public Function CreateShortcuts(ByVal strUserID As String) As Boolean
            Dim strQry As String

            If CommonFxn.ExecuteQuery("Begin Tran") < 0 Then
                ExMessageString = "DB connectivity failed!"
                Return False
            End If

            ' -- Delete User's Shortcuts -------------------------------------
            If Not DeleteShortcuts(strUserID) Then
                CommonFxn.ExecuteQuery("RollBack Tran")
                ExMessageString = "Could not reset Shortcut Menu."
                Return False
            End If
            ' ----------------------------------------------------------------

            ' -- Generate Default Shortcuts ----------------------------------
            strQry = " Insert Into UserShortcuts (UserID, OptionID, OptionName, SeqNo, recDt ) " & _
                " Select '" & Trim(strUserID) & "' As UserID, OptionID, OptionName, SeqNo, getdate() as recDt " & _
                " From UserShortcuts " & _
                " where UserID is null " & _
                " Order by SeqNo "
            If CommonFxn.ExecuteQuery(strQry) < 0 Then
                CommonFxn.ExecuteQuery("RollBack Tran")
                ExMessageString = "Could not generate Shortcut Menu."
                Return False
            End If
            ' ----------------------------------------------------------------
            CommonFxn.ExecuteQuery("COMMIT TRAN")
            ExMessageString = "Shortcut Menu is generated using system's default settings"
            Return True
        End Function
        Public Function DeleteShortcuts(ByVal strUserID As String) As Boolean
            Dim strQry As String
            strQry = " Delete UserShortcuts " & _
                " Where UserID " & IIf(Trim(strUserID) = "", "is null", " = '" & strUserID & "'") & " "
            If CommonFxn.ExecuteQuery(strQry) < 0 Then Return False
            Return True
        End Function
#End Region

#Region " Solpart Menu "
        Public Function ClearSolpartMenu(ByVal SPMenu As SolpartWebControls.SolpartMenu) As Boolean
            Dim intMenuLoop As Integer

            Try
                For intMenuLoop = SPMenu.MenuItems.Count - 1 To 0 Step -1
                    ClearSolpartMenuNode(SPMenu.MenuItems(intMenuLoop))
                    SPMenu.MenuItems.Remove(SPMenu.MenuItems(intMenuLoop))
                Next
            Catch ex As Exception
                Return False
            End Try

            Return True
        End Function
        Public Function ClearSolpartMenuNode(ByVal SPNode As Solpart.WebControls.SPMenuItemNode) As Boolean
            Dim intItemLoop As Integer

            Try
                For intItemLoop = SPNode.Children.Count - 1 To 0 Step -1
                    SPNode.Children.Remove(SPNode.Children(intItemLoop))
                Next
            Catch ex As Exception
                Return False
            End Try

            Return True
        End Function
#End Region

#Region " Common Functions"
        Public Function GetOption(ByVal strOptionList As String) As DataTable
            Dim i As Integer
            Dim strOptList, strSQL, arrOpt() As String
            Dim ds As DataSet

            arrOpt = strOptionList.Split("|")

            strOptList = ""
            For i = 0 To arrOpt.Length - 1
                If Trim(arrOpt(i)) <> "" Then
                    strOptList &= IIf(Trim(strOptList) = "", "", " Or ") & " OptionID like '" & Trim(arrOpt(i)) & "%'"
                End If
            Next

            strSQL = " Select OptionID, ExtraParam, Substring(OptionID,1,6) As OptionID1 " & _
                " From UserRight Where UserId = '" & CommonFxn.User.ID & "' " & _
                " And (" & IIf(Trim(strOptList) = "", "1=2", strOptList) & ") " & _
                " Order by OptionID "
            ds = CommonFxn.GetData(strSQL)
            Return ds.Tables(0)
        End Function
        Public Function GetOption(ByVal dtOpt As DataTable, ByVal strOption As String, Optional ByVal strExtraParam As String = "") As Boolean
            If IsNothing(dtOpt) Then Return False
            If dtOpt.Rows.Count < 1 Then Return False
            Dim strExpr As String
            strExpr = "" & IIf(Trim(strOption).Length > 6, "OptionID", "OptionID1") & " = '" & strOption & "' "
            If Trim(strExtraParam) <> "" Then strExpr &= " and  ExtraParam = '" & Trim(strExtraParam) & "'"
            If dtOpt.Select(strExpr).Length < 1 Then Return False
            Return True
        End Function
        Public Function GetPartnersURL(ByVal strLinkType As String, ByVal strCustomerID As String, ByVal strVendorD As String) As String
            Dim strQry As String
            Dim ds As DataSet

            strQry = "Select WebUrl, AssoType From AssoLink " & _
                " Where LinkType = '" & Trim(strLinkType) & "' And AssoType = '01' And AssoID = '" & Trim(strCustomerID) & "' And ISNULL(WebUrl,'') <> '' " & _
                " UNION " & _
                " Select WebUrl, AssoType From AssoLink " & _
                " Where LinkType = '" & Trim(strLinkType) & "' And AssoType = '02' And AssoID = '" & Trim(strVendorD) & "' And ISNULL(WebUrl,'') <> '' " & _
                " Order by AssoType "
            ds = CommonFxn.GetData(strQry)
            If ds.Tables(0).Rows.Count < 1 Then Return ""
            Return ds.Tables(0).Rows(0).Item(0)

            'GetPartnersURL = RetrieveInfo("AssoLink", _
            '    "LinkType = '" & Trim(strLinkType) & "' And AssoType = '" & Trim(strAssoType) & "' And AssoID = '" & Trim(strAssoID) & "'", "WebUrl")
        End Function
        Public Function GetNextSrNo(ByVal _Serial As Integer, ByVal _Type As String) As String
            If _Type.ToUpper() <> "C" Then Return Format(_Serial, "0")

            Dim iDiv, iRem, iBase As Integer
            Dim sNo As String
            iDiv = 0 : iRem = 0

            iBase = IIf(_Type = "c", 97, 65)

            iDiv = System.Math.DivRem(_Serial - 1, 26, iRem)

            sNo = ""
            If iDiv > 0 Then sNo &= Convert.ToChar(iDiv + iBase - 1).ToString()
            sNo &= Convert.ToChar(iRem + iBase).ToString()

            Return sNo
        End Function
        Public Function GetReport(ByVal strRepoId As String, ByVal strMoreCriteria As String, ByVal arrMoreCriteria() As String, ByRef blnFilterApplicable As Boolean) As DataTable
            Dim dtReport As New DataTable
            Select Case strRepoId
                Case "011"              ' Style Library Listing
                    dtReport = RepFxn.StyleLibraryListing011()

                Case "011T"              ' Style - Test Report Listing
                    dtReport = RepFxn.POTestReportForAStyle011T()

                Case "012045"              ' PO Exception Reporting
                    dtReport = RepFxn.ExceptionReportingPO()

                Case "012047"              ' SR Exception Reporting
                    dtReport = RepFxn.ExceptionReportingSR()

                Case "012048"              ' Task to-do Exception Reporting
                    dtReport = RepFxn.ExceptionReportingTaskToDo()

                Case "212045"              ' ALL PO Exception Reporting
                    dtReport = RepFxn.ExceptionReportingALLPO

                Case "212047"              ' ALL SR Exception Reporting
                    dtReport = RepFxn.ExceptionReportingALLSR

                Case "016"              ' SR Listing
                    dtReport = RepFxn.SRListing016()

                Case "301069000"              ' EDI Listing
                    dtReport = RepFxn.EDIListing301069000(arrMoreCriteria(0), arrMoreCriteria(1), arrMoreCriteria(2))

                Case "017", "017PO", "017IL"              ' PO Listing
                    dtReport = RepFxn.POListing017()

                Case "117", "117PO"              ' Purchase Order - Price Comparison
                    dtReport = RepFxn.POPriceListing117()
                    blnFilterApplicable = False

                Case "217", "217PO"              ' PO Tracking
                    dtReport = RepFxn.POTracking217()

                Case "219", "219PO"         ' PO Modification Log
                    dtReport = RepFxn.POModificationLog219()

                Case "119", "119PO"         ' PO Test Report Status
                    dtReport = RepFxn.POTestReportListing119()

                Case "217QA"              ' PO QA MIS
                    dtReport = RepFxn.POTracking217QA()

                Case "218"              ' pre Production
                    dtReport = RepFxn.POTracking218()

                Case "221"                  ' PO Tracking (Extended) For CAZ
                    dtReport = RepFxn.POTracking221()

                Case "317"                  '  PO History
                    dtReport = RepFxn.POHistory317()

                Case "019"
                    dtReport = RepFxn.POvsShipmentListing()

                    '------------------------------------------------------------

                Case "STK076"              ' Stock Statement
                    dtReport = RepFxn.StockStatement076()
                    '------------------------------------------------------------

                Case "096"
                    dtReport = RepFxn.CommentLog096()

                Case "120", "120A"              ' QR Inspection Listing
                    If strRepoId = "120A" Then
                        dtReport = RepFxn.QRInspectionListing120A()
                    Else
                        dtReport = RepFxn.QRInspectionListing120()
                    End If

                Case "220"              ' QR Inspection Calendar
                    dtReport = RepFxn.QRInspectionCalendar220()

                Case "021"              ' Invoice Listing
                    dtReport = RepFxn.InvoiceListing021()

                Case "022"              ' Payment Listing
                    dtReport = RepFxn.GeneratePaymentListing()

                Case "022C"              ' Commision Listing
                    dtReport = RepFxn.GenerateCommissionListing()

                Case "023"              ' Shipping Consolidation Listing
                    dtReport = RepFxn.VesselListing023()

                Case "DN01"              ' Debit Note Listing
                    dtReport = RepFxn.DebitNoteListingDN01()

                Case "025"              ' Claim Listing
                    dtReport = RepFxn.GenerateClaimListing()

                Case "QI018"              ' Quality Issue Listing
                    dtReport = RepFxn.GenerateQIListing()

                Case "0280"              ' PO Final (AWB) Consolidation Listing
                    dtReport = RepFxn.POVesselListing0280()

                Case "0282"              ' PO Initial Consolidation Listing
                    dtReport = RepFxn.POVesselListing0282()

                Case "127"              ' Compliance Audit Listing
                    dtReport = RepFxn.ComplianceAudit127(strMoreCriteria)

                Case "108"              ' Inspection Level Listing
                    dtReport = RepFxn.InspectionLevelListing()
                    blnFilterApplicable = False

                Case "109"              ' Quality Level Listing
                    dtReport = RepFxn.QualityLevelListing()
                    blnFilterApplicable = False

                Case "110"              ' Material Listing
                    dtReport = RepFxn.MaterialListing110(arrMoreCriteria(0), arrMoreCriteria(1))
                    blnFilterApplicable = False

                Case "CUSTDEPT"              ' Customer Department Listing
                    dtReport = RepFxn.CustomerDepartmentListing()

                Case "USER"              ' User Master Report
                    dtReport = RepFxn.UserMasterListing()
                    blnFilterApplicable = False

                    'Case "MIS080"              ' Order Execution Time Cycle
                    '    'dtReport = RepFxn.OrderExecutionCheck()
                    '    dtReport = RepFxn.OrderExecution()
                    '    strFooter = RepFxn.strSelectionString



            End Select
            Return dtReport
        End Function

#Region " Convert number to Words Functions"
        Function AmountToWords(ByVal MyNumber As String, Optional ByVal SubCurrency As String = "Points") As String
            Dim Dollars As String = ""
            Dim Cents As String = ""
            Dim Temp As String = ""
            Dim DecimalPlace, Count As Integer
            Dim Place(9) As String
            Place(2) = " Thousand "
            Place(3) = " Million "
            Place(4) = " Billion "
            Place(5) = " Trillion "
            ' String representation of amount.
            MyNumber = Trim(Str(MyNumber))
            ' Position of decimal place 0 if none.
            DecimalPlace = InStr(MyNumber, ".")
            ' Convert cents and set MyNumber to dollar amount.
            If DecimalPlace > 0 Then
                Cents = GetTens(Left(Mid(MyNumber, DecimalPlace + 1) & _
                "00", 2))
                MyNumber = Trim(Left(MyNumber, DecimalPlace - 1))
            End If
            Count = 1
            Do While MyNumber <> ""
                Temp = GetHundreds(Right(MyNumber, 3))
                If Temp <> "" Then Dollars = Temp & Place(Count) & Dollars
                If Len(MyNumber) > 3 Then
                    MyNumber = Left(MyNumber, Len(MyNumber) - 3)
                Else
                    MyNumber = ""
                End If
                Count = Count + 1
            Loop

            If Trim(Cents) <> "" Then Cents = " and " & SubCurrency & " " & Cents & ""
            AmountToWords = Dollars & Cents
        End Function
        ' Converts a number from 100-999 into text 
        Function GetHundreds(ByVal MyNumber As String) As String
            Dim Result As String
            If Val(MyNumber) = 0 Then : Return "" : Exit Function : End If
            MyNumber = Right("000" & MyNumber, 3)
            ' Convert the hundreds place.
            If Mid(MyNumber, 1, 1) <> "0" Then
                Result = GetDigit(Mid(MyNumber, 1, 1)) & " Hundred "
            End If
            ' Convert the tens and ones place.
            If Mid(MyNumber, 2, 1) <> "0" Then
                Result = Result & GetTens(Mid(MyNumber, 2))
            Else
                Result = Result & GetDigit(Mid(MyNumber, 3))
            End If
            GetHundreds = Result
        End Function
        ' Converts a number from 10 to 99 into text. 
        Function GetTens(ByVal TensText As String) As String
            Dim Result As String
            Result = ""           ' Null out the temporary function value.
            If Val(Left(TensText, 1)) = 1 Then   ' If value between 10-19...
                Select Case Val(TensText)
                    Case 10 : Result = "Ten"
                    Case 11 : Result = "Eleven"
                    Case 12 : Result = "Twelve"
                    Case 13 : Result = "Thirteen"
                    Case 14 : Result = "Fourteen"
                    Case 15 : Result = "Fifteen"
                    Case 16 : Result = "Sixteen"
                    Case 17 : Result = "Seventeen"
                    Case 18 : Result = "Eighteen"
                    Case 19 : Result = "Nineteen"
                    Case Else
                End Select
            Else                                 ' If value between 20-99...
                Select Case Val(Left(TensText, 1))
                    Case 2 : Result = "Twenty "
                    Case 3 : Result = "Thirty "
                    Case 4 : Result = "Forty "
                    Case 5 : Result = "Fifty "
                    Case 6 : Result = "Sixty "
                    Case 7 : Result = "Seventy "
                    Case 8 : Result = "Eighty "
                    Case 9 : Result = "Ninety "
                    Case Else
                End Select
                Result = Result & GetDigit _
                (Right(TensText, 1))  ' Retrieve ones place.
            End If
            GetTens = Result
        End Function
        ' Converts a number from 1 to 9 into text. 
        Function GetDigit(ByVal Digit As String) As String
            Select Case Val(Digit)
                Case 1 : GetDigit = "One"
                Case 2 : GetDigit = "Two"
                Case 3 : GetDigit = "Three"
                Case 4 : GetDigit = "Four"
                Case 5 : GetDigit = "Five"
                Case 6 : GetDigit = "Six"
                Case 7 : GetDigit = "Seven"
                Case 8 : GetDigit = "Eight"
                Case 9 : GetDigit = "Nine"
                Case Else : GetDigit = ""
            End Select
        End Function
#End Region

#End Region

#Region " Fix URL "
        Public Function FixJSText(ByVal sVal As String) As String
            sVal = Replace(sVal, "\", "\\")
            sVal = Replace(sVal, "'", "\'")
            sVal = Replace(sVal, Chr(34), "\" & Chr(34))
            sVal = Replace(sVal, vbCrLf, "\n")
            Return sVal
        End Function
        Public Function FixURL(ByVal sVal As String, Optional ByVal bRetreive As Boolean = True) As String
            If String.IsNullOrEmpty(sVal) Then Return ""
            Dim iLoop As Integer
            Dim sList, aRow(), aVal() As String

            sList = "')COL()Q(" _
                & ")ROW(" & Chr(34) & ")COL()DQ(" _
                & ")ROW(`)COL()RQ(" _
                & ")ROW(" & "\)COL()BS(" _
                & ")ROW(" & "/)COL()FS(" _
                & ")ROW(" & "&)COL()A(" _
                & ")ROW(" & "#)COL()H("  ' & ")ROW(" & "?)COL()QS("

            If Not bRetreive Then sVal = Replace(sVal, vbCrLf, " ")

            aRow = Split(sList, ")ROW(")
            For iLoop = 0 To aRow.Length - 1
                aVal = Split(aRow(iLoop), ")COL(")
                If aVal.Length < 2 OrElse aVal(0) = "" OrElse aVal(1) = "" Then Continue For
                If bRetreive Then
                    sVal = Replace(sVal, aVal(1), aVal(0))
                Else : sVal = Replace(sVal, aVal(0), aVal(1))
                End If
            Next
            Return sVal
        End Function
#End Region

#Region " HTML Functions "
        Public Function MakeTD(ByVal sInnerHtml As String, ByVal bNoWrap As Boolean, ByVal iRowSpan As Integer, ByVal iColSpan As Integer, ByVal sWidth As String, ByVal sAlign As String, _
                    ByVal sVAlign As String, ByVal sClass As String, ByVal sAttribute As String, ByVal sStyle As String) As HtmlTableCell
            Dim td As New HtmlTableCell()

            If sInnerHtml <> "" Then
                td.InnerHtml = sInnerHtml
            End If

            If iRowSpan > 1 Then
                td.RowSpan = iRowSpan
            End If
            If iColSpan > 1 Then
                td.ColSpan = iColSpan
            End If
            td.NoWrap = bNoWrap

            If sAlign <> "" Then
                td.Align = sAlign
            End If
            If sVAlign <> "" Then
                td.VAlign = sVAlign
            End If

            If sClass <> "" Then
                td.Attributes.Add("class", sClass)
            End If

            Dim iLoop As Integer
            Dim sRow As String(), sCol As String()
            If sStyle <> "" Then
                sRow = sStyle.Split(";"c)
                For iLoop = 0 To sRow.Length - 1
                    sCol = sRow(iLoop).Split(":"c)
                    If sCol.Length < 2 OrElse sCol(0) = "" OrElse sCol(1) = "" Then
                        Continue For
                    End If
                    Try
                        td.Style.Add(sCol(0), sCol(1))
                    Catch
                    End Try
                Next
            End If

            If sAttribute <> "" Then
                sRow = sAttribute.Split(Convert.ToChar(27))
                For iLoop = 0 To sRow.Length - 1
                    sCol = sRow(iLoop).Split(Convert.ToChar(7))
                    If sCol.Length < 2 OrElse sCol(0) = "" OrElse sCol(1) = "" Then
                        Continue For
                    End If
                    Try
                        td.Attributes.Add(sCol(0), sCol(1))
                    Catch
                    End Try
                Next
            End If

            Return td
        End Function

        Public Function PutHtmlImage(ByVal sSrc As String, ByVal sAlt As String, ByVal sOnClick As String) As HtmlImage
            Return PutHtmlImage("", sSrc, sAlt, sOnClick, "", "")
        End Function

        Public Function PutHtmlImage(ByVal sID As String, ByVal sSrc As String, ByVal sAlt As String, ByVal sOnClick As String, ByVal sStyle As String) As HtmlImage
            Return PutHtmlImage(sID, sSrc, sAlt, sOnClick, sStyle, "")
        End Function

        Public Function PutHtmlImage(ByVal sID As String, ByVal sSrc As String, ByVal sAlt As String, ByVal sOnClick As String, ByVal sStyle As String, ByVal sAttribute As String) As HtmlImage
            Dim img As New HtmlImage()
            Dim i As Integer
            Dim aArr As String(), aRow As String()

            img.ID = sID
            img.Src = ResolveUrl(sSrc)
            If Not String.IsNullOrEmpty(sAlt) Then
                img.Alt = sAlt
                img.Attributes.Add("title", sAlt)
            End If

            If Not String.IsNullOrEmpty(sOnClick) Then
                img.Attributes.Add("onclick", sOnClick)
                img.Style.Add("cursor", "pointer")
            End If

            If Not String.IsNullOrEmpty(sStyle) Then
                aArr = sStyle.Split("|"c)
                For i = 0 To aArr.Length - 1
                    If String.IsNullOrEmpty(aArr(i)) Then
                        Continue For
                    End If
                    aRow = aArr(i).Split("~"c)
                    If Not String.IsNullOrEmpty(aRow(0)) AndAlso Not String.IsNullOrEmpty(aRow(1)) Then
                        img.Style.Add(aRow(0), aRow(1))
                    End If
                Next
            End If

            If Not String.IsNullOrEmpty(sAttribute) Then
                aArr = sAttribute.Split(Convert.ToChar(27))
                For i = 0 To aArr.Length - 1
                    If String.IsNullOrEmpty(aArr(i)) Then
                        Continue For
                    End If
                    aRow = aArr(i).Split(Convert.ToChar(7))
                    If Not String.IsNullOrEmpty(aRow(0)) AndAlso Not String.IsNullOrEmpty(aRow(1)) Then
                        img.Attributes.Add(aRow(0), aRow(1))
                    End If
                Next
            End If

            Return img
        End Function

        Public Function CreateHtmlCheckbox(ByVal sID As String, ByVal sValue As String, ByVal bChecked As Boolean, ByVal sAttribute As String) As HtmlInputCheckBox
            Dim chk As New HtmlInputCheckBox()
            chk.ID = sID
            chk.Value = sValue
            chk.Checked = bChecked
            If Not String.IsNullOrEmpty(sAttribute) Then
                chk.Attributes.Add("onclick", sAttribute)
            End If
            Return chk
        End Function

#End Region

#Region " Work on Iconic Status "
        Public Enum IconListType
            Tick = 0
            Done_HourGlass = 1
            Star = 2
            Flags = 3
            Checkbox = 4
            CheckboxTriState = 5
        End Enum
        Public Function IconicStatus_Set(ByVal sContext As String, ByVal sID As String, ByVal sStatus As String, ByVal iconListType__1 As IconListType) As String
            Dim iVal As Integer
            Dim sTableName As String = "", sFields As String = "", sFilter As String = ""

            ' ---- Identify Visibility Status --------------------------------------
            iVal = IconicStatus_ID(sStatus, iconListType__1)
            iVal = ((iVal + 1) Mod IIf((iconListType__1 = IconListType.Flags OrElse iconListType__1 = IconListType.CheckboxTriState), 3, 2))
            ' ----------------------------------------------------------------------

            ' ---- Identify Context Parameters -------------------------------------
            Select Case sContext.ToLower()
                Case "_report_config_user"          ' Report Configure Rights ==> Add User
                    sTableName = "ComplianceDetailsComments"
                    sFilter = "ID = '" & sID & "'"
                    sFields = "Visibility = " & iVal.ToString() & ""
                    Exit Select
                    '#End Region

            End Select
            If String.IsNullOrEmpty(sTableName) OrElse String.IsNullOrEmpty(sFilter) OrElse String.IsNullOrEmpty(sFields) Then
                Return "Unable to identify Context!"
            End If
            ' ----------------------------------------------------------------------

            ' ---- Identify Visibility Icon ----------------------------------------
            sStatus = IconicStatus_Icon(iVal, iconListType__1)
            ' ----------------------------------------------------------------------
            Return sStatus
        End Function
        Public Function IconicStatus_Icon(ByVal iStatus As Integer, ByVal iconListType__1 As IconListType) As String
            Dim sVal As String = ""
            Select Case iconListType__1
                Case IconListType.Tick
                    sVal = IIf((iStatus > 0), "accept", "blank")
                    Exit Select
                Case IconListType.Done_HourGlass
                    sVal = IIf((iStatus > 0), "accept", "hourglass")
                    Exit Select
                Case IconListType.Star
                    sVal = IIf((iStatus > 0), "starred", "starred_grey")
                    Exit Select
                Case IconListType.Flags
                    If iStatus = 2 Then
                        sVal = "flag_red"
                    ElseIf iStatus = 1 Then
                        sVal = "flag_yellow"
                    Else
                        sVal = "flag_grey"
                    End If
                    Exit Select
                Case IconListType.Checkbox
                    sVal = IIf((iStatus > 0), "checkbox_tick", "checkbox_empty")
                    Exit Select
                Case IconListType.CheckboxTriState
                    If iStatus = 2 Then
                        sVal = "checkbox_tick"
                    ElseIf iStatus = 1 Then
                        sVal = "checkbox_half"
                    Else
                        sVal = "checkbox_empty"
                    End If
                    Exit Select
            End Select
            sVal = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/" & sVal & ".gif"
            Return sVal
        End Function
        Public Function IconicStatus_ID(ByVal sStatus As String, ByVal iconListType__1 As IconListType) As Integer
            Dim iVal As Integer = 0
            Select Case iconListType__1
                Case IconListType.Tick, IconListType.Done_HourGlass
                    iVal = IIf((sStatus.IndexOf("accept") > 0), 1, 0)
                    Exit Select
                Case IconListType.Star
                    iVal = IIf((sStatus.IndexOf("starred") > 0), 1, 0)
                    Exit Select
                Case IconListType.Flags
                    If sStatus.IndexOf("_red") > 0 Then
                        iVal = 2
                    ElseIf sStatus.IndexOf("_yellow") > 0 Then
                        iVal = 1
                    Else
                        iVal = 0
                    End If
                    Exit Select
                Case IconListType.Checkbox
                    iVal = IIf((sStatus.IndexOf("_tick") > 0), 1, 0)
                    Exit Select
                Case IconListType.CheckboxTriState
                    If sStatus.IndexOf("_tick") > 0 Then
                        iVal = 2
                    ElseIf sStatus.IndexOf("_half") > 0 Then
                        iVal = 1
                    Else
                        iVal = 0
                    End If
                    Exit Select
            End Select
            Return iVal
        End Function
#End Region

#Region " Icon Library "
        Public Function GetIcon(ByVal iIcon As IconInfoTypeEnum) As String
            Dim sIcon As String

            sIcon = GetCollection(cIconLibrary, iIcon)
            If Trim(sIcon) = "" Then Return ""

            sIcon = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysimages/" & sIcon
            Return sIcon
        End Function
        Public Function GetIconInt(ByVal iIcon As Integer) As String
            Dim sIcon As String

            sIcon = GetCollection(cIconLibrary, iIcon)
            If Trim(sIcon) = "" Then Return ""

            sIcon = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysimages/" & sIcon
            Return sIcon
        End Function
        Dim cIconLibrary As Collection
        Public Enum IconInfoTypeEnum
            Blank = 0

            ClipIcon = 41
            ClipEmpty = 42
            ClipRed = 43

            LockIcon = 46
            UnlockIcon = 47
            KeyIcon = 48

            Hourglass = 51
            HourglassKey = 52
            HourglassMinus = 53
            HourglassRed = 54

            FlagGrey = 61
            FlagYellow = 62
            FlagRed = 63

            StarGrey = 66
            StarIcon = 67

            CheckboxEmpty = 71
            CheckboxTriState = 72
            CheckboxTick = 73

            CloseRed = 76
            OpenRed = 77
            CloseBlue = 78
            OpenBlue = 79

            HandIcon = 80
            AcceptIcon = 81
            AcceptRed = 82
            Ready = 84
            ReadyStar = 85

            CrossGrey = 86
            CrossBlue = 87
            CrossRed = 105

            SailedIcon = 88
            LoadedIcon = 89

            HelpIcon = 99
            InfoIcon = 100
            FilterIcon = 101
            AddIcon = 102
            EditIcon = 103
            PrintIcon = 104

            UndoIcon = 106
            RedoIcon = 107

            AlertIcon = 110
            MailRead = 111
            MailUnread = 112
            LoopIcon = 116
            Wizard = 117
            ExitIcon = 119
            DownloadFile = 121
            DownloadHeavyFile = 122
            UploadFile = 124

            MoveBack = 151
            MoveFirst = 152
            MoveLast = 153
            MoveNext = 154

            EnclosuresNone = 181
            Enclosures = 182
        End Enum

        Private Sub InitIcon()
            cIconLibrary = New Collection()

            ' ---------------- Heading -----------------------------------------------------------------
            SetCollection(cIconLibrary, "blank.gif", "0")

            SetCollection(cIconLibrary, "clip.gif", "41")
            SetCollection(cIconLibrary, "clipempty.gif", "42")
            SetCollection(cIconLibrary, "clipRed.gif", "43")

            SetCollection(cIconLibrary, "lock.gif", "46")
            SetCollection(cIconLibrary, "unlock.gif", "47")
            SetCollection(cIconLibrary, "key.gif", "48")

            SetCollection(cIconLibrary, "hourglass.gif", "51")
            SetCollection(cIconLibrary, "hourglass_Key.gif", "52")
            SetCollection(cIconLibrary, "hourglass_ve.gif", "53")
            SetCollection(cIconLibrary, "hourglass_red.gif", "54")

            SetCollection(cIconLibrary, "flag_grey.gif", "61")
            SetCollection(cIconLibrary, "flag_yellow.gif", "62")
            SetCollection(cIconLibrary, "flag_red.gif", "63")

            SetCollection(cIconLibrary, "starred_grey.gif", "66")
            SetCollection(cIconLibrary, "starred.gif", "67")

            SetCollection(cIconLibrary, "checkbox_empty.gif", "71")
            SetCollection(cIconLibrary, "checkbox_half.gif", "72")
            SetCollection(cIconLibrary, "checkbox_tick.gif", "73")

            SetCollection(cIconLibrary, "BookClosr.gif", "76")
            SetCollection(cIconLibrary, "BookOpenr.gif", "77")
            SetCollection(cIconLibrary, "icon_book.gif", "78")
            SetCollection(cIconLibrary, "icon_bookopen.gif", "79")

            SetCollection(cIconLibrary, "hand.gif", "80")
            SetCollection(cIconLibrary, "accept.gif", "81")
            SetCollection(cIconLibrary, "accept_red.gif", "82")
            SetCollection(cIconLibrary, "ready.gif", "84")
            SetCollection(cIconLibrary, "ready_star.gif", "85")

            SetCollection(cIconLibrary, "cross.gif", "86")
            SetCollection(cIconLibrary, "cancel.gif", "87")

            SetCollection(cIconLibrary, "icon_sailed.gif", "88")
            SetCollection(cIconLibrary, "icon_loaded.png", "89")

            SetCollection(cIconLibrary, "help.gif", "99")
            SetCollection(cIconLibrary, "info.gif", "100")
            SetCollection(cIconLibrary, "filter.gif", "101")
            SetCollection(cIconLibrary, "add.gif", "102")
            SetCollection(cIconLibrary, "edit.gif", "103")
            SetCollection(cIconLibrary, "Print.jpg", "104")
            SetCollection(cIconLibrary, "inactive.gif", "105")

            SetCollection(cIconLibrary, "undo.gif", "106")
            SetCollection(cIconLibrary, "redo.gif", "107")

            SetCollection(cIconLibrary, "alert.gif", "110")
            SetCollection(cIconLibrary, "read.gif", "111")
            SetCollection(cIconLibrary, "unread.gif", "112")
            SetCollection(cIconLibrary, "actloop.gif", "116")
            SetCollection(cIconLibrary, "wizard.gif", "117")
            SetCollection(cIconLibrary, "exit.gif", "119")
            SetCollection(cIconLibrary, "icon_download.png", "121")
            SetCollection(cIconLibrary, "icon_download.gif", "122")
            SetCollection(cIconLibrary, "icon_upload.gif", "124")

            SetCollection(cIconLibrary, "move_back.gif", "151")
            SetCollection(cIconLibrary, "move_first.gif", "152")
            SetCollection(cIconLibrary, "move_Last.gif", "153")
            SetCollection(cIconLibrary, "move_next.gif", "154")

            SetCollection(cIconLibrary, "icon_saveallempty.gif", "181")
            SetCollection(cIconLibrary, "icon_saveall.gif", "182")
            ' ------------------------------------------------------------------------------------------
        End Sub
#End Region

#Region " Purchase Order Status "
        Public Enum StatusType
            Icon = 0
            Caption = 1
        End Enum
        Public Function PurchaseOrderStatus(ByVal iStatus As Integer, Optional ByVal statusType__1 As StatusType = StatusType.Icon, Optional ByVal IsPOApprovalEnabled As Boolean = False, Optional ByVal iLanType As DictionaryCaption.LanguageType = DictionaryCaption.LanguageType.None) As String
            Dim strValue As String
            Select Case iStatus
                Case 70             '' Approved
                    If statusType__1 = StatusType.Caption Then
                        If IsNothing(DicCapFxn) OrElse iLanType = DictionaryCaption.LanguageType.None Then
                            strValue = IIf(IsPOApprovalEnabled, "Approved & Locked", "")
                        Else
                            strValue = IIf(IsPOApprovalEnabled, DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~24"), "")
                        End If
                    Else : strValue = GetIcon(IIf(IsPOApprovalEnabled, IconInfoTypeEnum.KeyIcon, IconInfoTypeEnum.Blank))
                    End If
                Case 20             '' On Hold
                    If statusType__1 = StatusType.Caption Then
                        If IsNothing(DicCapFxn) OrElse iLanType = DictionaryCaption.LanguageType.None Then
                            strValue = "On Hold"
                        Else
                            strValue = DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~25")
                        End If
                    Else : strValue = GetIcon(IconInfoTypeEnum.HandIcon)
                    End If
                Case 50             '' Cancel
                    If statusType__1 = StatusType.Caption Then
                        If IsNothing(DicCapFxn) OrElse iLanType = DictionaryCaption.LanguageType.None Then
                            strValue = "Cancelled"
                        Else
                            strValue = DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~26")
                        End If
                    Else : strValue = GetIcon(IconInfoTypeEnum.CloseRed)
                    End If
                Case 65             '' Closed
                    If statusType__1 = StatusType.Caption Then
                        If IsNothing(DicCapFxn) OrElse iLanType = DictionaryCaption.LanguageType.None Then
                            strValue = "Closed"
                        Else
                            strValue = DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~27")
                        End If
                    Else : strValue = GetIcon(IconInfoTypeEnum.CloseBlue)
                    End If
                Case Else             '' 0 - In-progress
                    If statusType__1 = StatusType.Caption Then
                        If IsNothing(DicCapFxn) OrElse iLanType = DictionaryCaption.LanguageType.None Then
                            strValue = IIf(IsPOApprovalEnabled, "Draft", "In-progress")
                        Else
                            strValue = DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~" & IIf(IsPOApprovalEnabled, "28", "29"))
                        End If
                    Else : strValue = GetIcon(IIf(IsPOApprovalEnabled, IconInfoTypeEnum.HourglassKey, IconInfoTypeEnum.OpenBlue))
                    End If
            End Select
            Return strValue
        End Function
#End Region

#Region "Vendor Purchase Order(VPO) Status"
        'Common Method in VPO For Status------------------------------------------By Deepak 15 Nov,14
        Public Function VPOStatus(ByVal iStatus As Integer, Optional ByVal StatusType As FrontCommon.StatusType = FrontCommon.StatusType.Icon) As String
            Dim strValue As String = ""
            Select Case iStatus
                Case 50            '' Cancel
                    If StatusType = FrontCommon.StatusType.Caption Then
                        strValue = "Cancelled"
                    Else : strValue = GetIcon(FrontCommon.IconInfoTypeEnum.CloseRed)
                    End If
                Case 65            '' Close
                    If StatusType = FrontCommon.StatusType.Caption Then
                        strValue = "Closed"
                    Else : strValue = GetIcon(FrontCommon.IconInfoTypeEnum.CloseBlue)
                    End If
                Case 70            '' Approve
                    If StatusType = FrontCommon.StatusType.Caption Then
                        strValue = "Approved"
                    Else : strValue = GetIcon(FrontCommon.IconInfoTypeEnum.AcceptIcon)
                    End If
                Case 20            '' Ready
                    If StatusType = FrontCommon.StatusType.Caption Then
                        strValue = "Ready"
                    Else : strValue = GetIcon(FrontCommon.IconInfoTypeEnum.ReadyStar)
                    End If
                Case 0             '' Open
                    If StatusType = FrontCommon.StatusType.Caption Then
                        strValue = "In-Progress"
                    Else : strValue = GetIcon(FrontCommon.IconInfoTypeEnum.OpenBlue)
                    End If
            End Select
            Return strValue
        End Function
#End Region

#Region "Common Status"
        'Common Method in For Status------------------------------------------By Deepak 18 Mar,15
        Public Function CommonStatus(ByVal iStatus As Integer, Optional ByVal StatusType As FrontCommon.StatusType = FrontCommon.StatusType.Icon, Optional ByVal sType As String = "") As String
            Dim strValue As String = ""
            Select Case iStatus
                Case 50            '' Cancel
                    If StatusType = FrontCommon.StatusType.Caption Then
                        strValue = "Cancelled"
                    Else : strValue = GetIcon(FrontCommon.IconInfoTypeEnum.CloseRed)
                    End If
                Case 65            '' Close
                    If StatusType = FrontCommon.StatusType.Caption Then
                        strValue = "Closed"
                    Else : strValue = GetIcon(FrontCommon.IconInfoTypeEnum.CloseBlue)
                    End If
                Case 85            '' Deallocate
                    If StatusType = FrontCommon.StatusType.Caption Then
                        strValue = "Deallocated"
                    Else : strValue = GetIcon(FrontCommon.IconInfoTypeEnum.UndoIcon)
                    End If
                Case 80            '' Release
                    If StatusType = FrontCommon.StatusType.Caption Then
                        strValue = "Released"
                    Else : strValue = GetIcon(FrontCommon.IconInfoTypeEnum.UnlockIcon)
                    End If
                Case 70            '' Approve
                    If StatusType = FrontCommon.StatusType.Caption Then
                        strValue = "Approved & Locked"
                    Else : strValue = GetIcon(IIf(sType = "CA", FrontCommon.IconInfoTypeEnum.AcceptIcon, FrontCommon.IconInfoTypeEnum.LockIcon))
                    End If
                Case 20            '' Ready
                    If StatusType = FrontCommon.StatusType.Caption Then
                        strValue = "Ready"
                    Else : strValue = GetIcon(FrontCommon.IconInfoTypeEnum.ReadyStar)
                    End If
                Case 18             '' On Hold
                    If StatusType = StatusType.Caption Then
                        strValue = "On Hold"
                    Else : strValue = GetIcon(FrontCommon.IconInfoTypeEnum.HandIcon)
                    End If
                Case 0             '' Open
                    If StatusType = FrontCommon.StatusType.Caption Then
                        strValue = "In-Progress"
                    Else : strValue = GetIcon(FrontCommon.IconInfoTypeEnum.OpenBlue)
                    End If
            End Select
            Return strValue
        End Function
#End Region

#Region "MRP Status"
        'Common Method in MRP For Status------------------------------------------By Deepak 26 Feb,15
        Public Function MRPStatus(ByVal iStatus As Integer, Optional ByVal statusType__1 As StatusType = StatusType.Icon, Optional ByVal IsMRPApprovalEnabled As Boolean = False, Optional ByVal iLanType As DictionaryCaption.LanguageType = DictionaryCaption.LanguageType.None) As String
            Dim strValue As String
            Select Case iStatus
                Case 70             '' Approved
                    If statusType__1 = StatusType.Caption Then
                        If IsNothing(DicCapFxn) OrElse iLanType = DictionaryCaption.LanguageType.None Then
                            strValue = IIf(IsMRPApprovalEnabled, "Approved & Locked", "")
                        Else
                            strValue = IIf(IsMRPApprovalEnabled, DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~24"), "")
                        End If
                    Else : strValue = GetIcon(IIf(IsMRPApprovalEnabled, IconInfoTypeEnum.KeyIcon, IconInfoTypeEnum.Blank))
                    End If
                Case 75             '' Verified
                    If statusType__1 = StatusType.Caption Then
                        If IsNothing(DicCapFxn) OrElse iLanType = DictionaryCaption.LanguageType.None Then
                            strValue = IIf(IsMRPApprovalEnabled, "Verified & Locked", "")
                        Else
                            strValue = IIf(IsMRPApprovalEnabled, DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~23"), "")
                        End If
                    Else : strValue = GetIcon(IIf(IsMRPApprovalEnabled, IconInfoTypeEnum.ReadyStar, IconInfoTypeEnum.Blank))
                    End If
                Case 20             '' On Hold
                    If statusType__1 = StatusType.Caption Then
                        If IsNothing(DicCapFxn) OrElse iLanType = DictionaryCaption.LanguageType.None Then
                            strValue = "On Hold"
                        Else
                            strValue = DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~25")
                        End If
                    Else : strValue = GetIcon(IconInfoTypeEnum.HandIcon)
                    End If
                Case 50             '' Cancel
                    If statusType__1 = StatusType.Caption Then
                        If IsNothing(DicCapFxn) OrElse iLanType = DictionaryCaption.LanguageType.None Then
                            strValue = "Cancelled"
                        Else
                            strValue = DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~26")
                        End If
                    Else : strValue = GetIcon(IconInfoTypeEnum.CloseRed)
                    End If
                Case 65             '' Closed
                    If statusType__1 = StatusType.Caption Then
                        If IsNothing(DicCapFxn) OrElse iLanType = DictionaryCaption.LanguageType.None Then
                            strValue = "Closed"
                        Else
                            strValue = DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~27")
                        End If
                    Else : strValue = GetIcon(IconInfoTypeEnum.CloseBlue)
                    End If
                Case Else             '' 0 - In-progress
                    If statusType__1 = StatusType.Caption Then
                        If IsNothing(DicCapFxn) OrElse iLanType = DictionaryCaption.LanguageType.None Then
                            strValue = IIf(IsMRPApprovalEnabled, "Draft", "In-progress")
                        Else
                            strValue = DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~" & IIf(IsMRPApprovalEnabled, "28", "29"))
                        End If
                    Else : strValue = GetIcon(IIf(IsMRPApprovalEnabled, IconInfoTypeEnum.HourglassKey, IconInfoTypeEnum.OpenBlue))
                    End If
            End Select
            Return strValue
        End Function
#End Region


#Region " Inspection Activity "
        Public Enum InspectionActivityGroup
            None = 0
            Initial = 1
            MidLine = 2
            Final = 3
            Prelim = 4
        End Enum
        Public Enum InspectionRules
            InspectionVersion = 1
            UpdatePOTnATarget = 6

            ActivityGroupWise = 10          '' Dummy - Seperator

            InspectionMode = 11
            SizeWiseQuantities = 12
            PortWiseQuantities = 16
            OnSiteTestsDuringInspection = 20
            FabricInspection = 22
            DigitalsPhotosImages = 24

            ProductPicture = 26
            ItemMeasurement = 28
            ProductSpecification = 30
            SampleCollectedDuringInspection = 32
            MoreParamFormat = 34
            TestReportsAsPerTnA = 36
            InspectionHistory = 38
            EnclosureAsPerPurchaseOrder = 40


            PackagingAppearance = 44
            PackagingMeasurement = 48
            CartonPackDetails = 52
            NoOfToInspectCartonCalculation = 55
            BarcodeDetails = 60

            AQLCalculations = 64
            SampleSize = 68
            WorkmanshipAndDefectChecklist = 72
            DefectListType = 76
            LinkWorkManShipToDigital = 78

            AdditionalDetails = 84
            VendorAcceptance = 88
            InspectionPrintFormat = 92
            InspectionReportSignatoryCenter = 96
        End Enum
        Public Function ActivityGroupID(ByVal sActivityID As String) As InspectionActivityGroup
            Dim iVal As Integer

            If Trim(sActivityID) = "" Or Mid(sActivityID, 1, 3) <> "SYS" Then Return 0
            iVal = Val(Mid(sActivityID, 7, 4))

            If iVal = 3 Then Return InspectionActivityGroup.Final
            If iVal = 2 Or (iVal >= 200 And iVal < 300) Then Return InspectionActivityGroup.MidLine
            If iVal = 1 Or (iVal >= 100 And iVal < 200) Then Return InspectionActivityGroup.Initial
            If iVal >= 10 And iVal < 100 Then Return InspectionActivityGroup.Prelim

            Return InspectionActivityGroup.None
        End Function
        Public Function ActivityRulesNPolicies(ByVal iRuleID As InspectionRules, ByVal sActivityID As String) As Int16
            Return ActivityRulesNPolicies(iRuleID, ActivityGroupID(sActivityID))
        End Function
        Public Function ActivityRulesNPolicies(ByVal iRuleID As InspectionRules, ByVal iActivityGroupID As InspectionActivityGroup) As Int16
            Dim iVal As Integer
            Dim sVal As String

            If Val(iRuleID) < 1 Or Val(iRuleID) > 99 Then Return 0

            If iRuleID < InspectionRules.ActivityGroupWise Then
                sVal = Format(Val(iRuleID), "00")
                Return Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~51~" & sVal))
            End If

            iVal = (iActivityGroupID * 100) + Val(iRuleID)
            iVal = Val(Mid(CommonFxn.Company.Company.Item("QualityReportConfig"), iVal, 1))

            Return iVal
        End Function
#End Region

#Region " Component One Controls "
#Region "Load C1 Calendar"
        'Add GetC1DateTextHTML (ImgTitle,TxtTitle) For ToolTip Logic------------------------------------------------By Deepak 14Nov2014
        Public Function GetC1DateTextHTML(ByVal strDateFieldID As String, ByVal sHiddenFieldID As String, ByVal strDateValue As String, _
                Optional ByVal iDtFormat As Integer = 0, Optional ByVal IsEnabled As Boolean = True, Optional ByVal IsMandatory As Boolean = False, _
                Optional ByVal iArrayIndex As Integer = 0, Optional ByVal IsHiddenRequired As Boolean = True, _
                Optional ByVal sOnDateChangeJS As String = "", _
                Optional ByVal showBorder As ShowMode = ShowMode.Always, Optional ByVal showImage As ShowMode = ShowMode.OnMouseOver, _
                Optional ByVal sWidth As String = "", Optional ByVal sClass As String = "", Optional ByVal sStyle As String = "", Optional ByVal TxtTitle As String = "", Optional ByVal ImgTitle As String = "") As String

            Dim strHTML, sDateFormat, sImageSource, strValue As String


            ' ------- Initalize Variables ----------------------------------
            sDateFormat = IIf(iDtFormat = 2, "MM-dd-yyyy", IIf(iDtFormat = 1, "dd-MM-yyyy", "dd-MMM-yyyy"))
            If Trim(sWidth) = "" Then sWidth = IIf(iDtFormat < 1, "86px", "80px")
            If Trim(sClass) = "" Then sClass = "questext2"
            sImageSource = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/images/CalendarIcon.gif"
            ' --------------------------------------------------------------

            ' ------- Build On Date Change JS ------------------------------
            If Trim(sOnDateChangeJS) = "" Then
                sOnDateChangeJS = "ValidatingDateField(this, " & iDtFormat & ", " & Chr(34) & sHiddenFieldID & Chr(34) & ", " & iArrayIndex & ", " & IIf(IsMandatory, "1", "0") & ")"
            End If
            If Trim(sOnDateChangeJS) <> "" Then sOnDateChangeJS = "onblur='javascript:" & sOnDateChangeJS & "'"
            ' --------------------------------------------------------------

            ' ------- Build Date Text HTML ---------------------------------
            strHTML = "<input type='text' id='" & strDateFieldID & "' name='" & strDateFieldID & "' maxlength='11' " _
                & " value='" & Trim(Replace(strDateValue, "'", "&#39;")) & "' " _
                & " " & IIf(IsEnabled, sOnDateChangeJS, " readonly ") & " " _
                & " class='InputNoBorder " & sClass & "' style='background-color: transparent; width:" & sWidth & "; margin-right: 2px; " & Trim(sStyle) & "' " & TxtTitle & "/>"
            ' --------------------------------------------------------------

            ' ------- Add Calendar Icon ------------------------------------
            If IsEnabled Then
                strValue = "ShowC1Calendar(" & Chr(34) & "img_" & strDateFieldID & "" & Chr(34) & ", " _
                    & Chr(34) & strDateFieldID & Chr(34) & ", " & Chr(34) & sDateFormat & Chr(34) & ")"
                strHTML &= "<img id='img_" & strDateFieldID & "' width='15' height='15' src='" & sImageSource & "' " _
                    & " onclick='" & strValue & "' " _
                    & " style='cursor:pointer; visibility:" & IIf(showImage = ShowMode.Always, "visible", "hidden") & ";' " & ImgTitle & "/>"
            End If
            ' --------------------------------------------------------------

            ' ------- Add Hidden Field -------------------------------------
            If IsHiddenRequired Then
                strHTML &= "<input id='" & sHiddenFieldID & "' name='" & sHiddenFieldID & "' type='hidden' value='" & strDateValue & "' />"
            End If
            ' --------------------------------------------------------------

            ' ------- Put a Border Around ----------------------------------
            strValue = "ShowC1DatePickerObject(this, " & Chr(34) & showBorder.ToString() & Chr(34) & ", " & Chr(34) & showImage.ToString() & Chr(34) & ", " _
                & " " & IIf(IsEnabled, "true", "false") & ", " & Chr(34) & "img_" & strDateFieldID & "" & Chr(34) & ", ##SHOW##)"

            strHTML = "<table id='dtpTbl_" & strDateFieldID & "' name='dtpTbl_" & strDateFieldID & "' cellspacing='0' cellpadding='0' valign='middle' border='0'><tr>" _
                & "<td nowrap style='border:" & IIf(showBorder = ShowMode.Always, "1pt solid silver", "1pt solid transparent") & ";' " _
                & " onmouseover='" & Replace(strValue, "##SHOW##", "true") & "' onmouseout='" & Replace(strValue, "##SHOW##", "false") & "'  >" _
                & strHTML & "</td></tr></table>"
            ' --------------------------------------------------------------

            Return strHTML
        End Function
        Public Function GetC1DateClientSideScript(ByVal c1DateCalendar As String) As System.Text.StringBuilder
            Dim sC1Script As New System.Text.StringBuilder

            sC1Script.Append("var sC1DateFormat, sC1CalendarID, sC1DateID;" & vbNewLine)
            ' ---- Show C1 Calendar ------------------------------------------------
            sC1Script.Append(" function ShowC1Calendar(sCalendarID, sDateID, sFormat, sMinDate, sMaxDate) {" & vbNewLine)
            sC1Script.Append("   sC1DateFormat = sFormat;" & vbNewLine)
            sC1Script.Append("   sC1CalendarID = sCalendarID;" & vbNewLine)
            sC1Script.Append("   sC1DateID = sDateID;" & vbNewLine)

            sC1Script.Append("   var oCalendar, oText, oDate, oMinDate, oMaxDate, dateToStr;" & vbNewLine)

            sC1Script.Append("   oCalendar = Sys.Application.findComponent('" & c1DateCalendar & "');" & vbNewLine)
            sC1Script.Append("   oText = document.getElementById(sC1DateID);" & vbNewLine)
            sC1Script.Append("   if (oCalendar == null || oText == null) return;" & vbNewLine)

            sC1Script.Append("  if(sFormat.startsWith('MM') && !sFormat.startsWith('dd')) {" & vbNewLine)
            sC1Script.Append("      dateToStr= DateToStringV5(new Date(oText.value),2); " & vbNewLine)
            sC1Script.Append("      oDate = StringToDateV5(dateToStr,2); " & vbNewLine)
            sC1Script.Append("    }" & vbNewLine)
            sC1Script.Append("  else" & vbNewLine)
            sC1Script.Append("      oDate = getDateEx(oText.value);" & vbNewLine)

            sC1Script.Append("    if(!IsBlank(oText.value)) {" & vbNewLine)
            sC1Script.Append("        oCalendar.set_selectedDate(oDate);" & vbNewLine)
            sC1Script.Append("        oCalendar.set_displayDate(oDate);" & vbNewLine)
            sC1Script.Append("    }" & vbNewLine)

            sC1Script.Append("    if (sMinDate != null && !IsBlank(sMinDate)) { " & vbNewLine)
            sC1Script.Append("          oMinDate = getDateEx(sMinDate);" & vbNewLine)
            sC1Script.Append("        if(oMindate != null) oCalendar.set_minDate(oMindate);" & vbNewLine)
            sC1Script.Append("    }" & vbNewLine)

            sC1Script.Append("    if (sMaxDate != null && !IsBlank(sMaxDate)) { " & vbNewLine)
            sC1Script.Append("          oMaxDate = getDateEx(sMaxDate);" & vbNewLine)
            sC1Script.Append("        if(oMaxDate != null) oCalendar.set_maxDate(oMaxDate);" & vbNewLine)
            sC1Script.Append("    }" & vbNewLine)

            sC1Script.Append("   oCalendar.refresh();" & vbNewLine)
            sC1Script.Append("   oCalendar.popupBeside(oText, C1.Web.UI.PositioningMode.bottomLeft);" & vbNewLine)
            sC1Script.Append("}" & vbNewLine)
            '' ----------------------------------------------------------------------

            '' ---- Hide C1 Calendar ------------------------------------------------
            sC1Script.Append("function HideC1Calendar() {" & vbNewLine)
            sC1Script.Append("    var oCalendar, oText;" & vbNewLine)

            sC1Script.Append("    if (sC1CalendarID == null || IsBlank(sC1CalendarID)) return;" & vbNewLine)
            sC1Script.Append("    if (sC1DateID == null || IsBlank(sC1DateID)) return;" & vbNewLine)

            sC1Script.Append("    oCalendar = Sys.Application.findComponent('" & c1DateCalendar & "');" & vbNewLine)
            sC1Script.Append("    oText = document.getElementById(sC1DateID);" & vbNewLine)
            sC1Script.Append("     if (oCalendar == null || oText == null) return;" & vbNewLine)

            sC1Script.Append("    var datestring = new Date(oCalendar.get_selectedDate());" & vbNewLine)
            sC1Script.Append("    var newdate = datestring.localeFormat(sC1DateFormat);" & vbNewLine)
            sC1Script.Append("    oText.value = newdate;" & vbNewLine)
            sC1Script.Append("    oText.focus();" & vbNewLine)
            sC1Script.Append("}" & vbNewLine)
            '' ----------------------------------------------------------------------

            Return sC1Script
        End Function
#End Region

#Region "Gererate Help TextBox Control"
        Public Function GetHelpHTMLTextBox(ByVal strHelpFieldID As String, ByVal sHiddenFieldID As String, Optional ByVal IsHiddenRequired As Boolean = True, _
                Optional ByVal sSelectedDs As String = "", Optional ByVal sSelectedID As String = "", _
                Optional ByVal IsEnabled As Boolean = True, Optional ByVal iArrayIndex As Integer = 0, _
                Optional ByVal showBorder As ShowMode = ShowMode.Always, Optional ByVal showHelpIcon As ShowMode = ShowMode.OnMouseOver, Optional ByVal showUndoIcon As ShowMode = ShowMode.OnMouseOver, _
                Optional ByVal sOpenHelpJS As String = "", Optional ByVal sUndoSelectionJS As String = "", _
                Optional ByVal sOnBlurJS As String = "", Optional ByVal sOnClickJS As String = "", _
                Optional ByVal sClass As String = "") As String

            Dim strHTML, sHelpImageSource, sResetImageSource, strValue As String

            ' ------- Initalize Variables ----------------------------------
            If Trim(sClass) = "" Then sClass = "questext2"
            sHelpImageSource = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/help.gif"
            sResetImageSource = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/undo.gif"
            If IsHiddenRequired And Trim(sSelectedID) = "" Then sSelectedID = "hd" & strHelpFieldID
            ' --------------------------------------------------------------

            ' ------- Build On Blur JS -------------------------------------
            If Trim(sOnBlurJS) = "" Then
                sOnBlurJS = "ValidatingHelpControl(this,  " & Chr(34) & sHiddenFieldID & Chr(34) & ", " & iArrayIndex & ")"
            End If
            ' --------------------------------------------------------------

            ' ------- Build On Click JS ------------------------------------
            If Trim(sOnClickJS) = "" Then
                sOnClickJS = ""
            End If
            If (sOpenHelpJS) = "" Then
                sOpenHelpJS = ""
            End If
            ' --------------------------------------------------------------

            If Trim(sOnBlurJS) <> "" Then sOnBlurJS = "onblur='javascript:" & sOnBlurJS & "'"

            If Trim(sOnClickJS) <> "" Then sOnClickJS = "onclick='javascript:" & sOnClickJS & "'"
            ' --------------------------------------------------------------

            ' ------- Start a Nested Table ---------------------------------
            strHTML = "<table cellspacing='0' cellpadding='0' valign='middle' border='0'><tr>"
            ' --------------------------------------------------------------

            ' ------- Build Help Text HTML ---------------------------------
            strHTML &= "<td nowrap width='98%'>" _
                & "<input type='text' id='" & strHelpFieldID & "' name='" & strHelpFieldID & "' " & sOnClickJS & " " _
                & " readonly value='" & Trim(Replace(sSelectedDs, "'", "&#39;")) & "' " _
                & " class='InputNoBorder " & sClass & "' style='background-color: transparent; width:100%' />"

            If IsHiddenRequired Then
                strHTML &= "<input id='" & sHiddenFieldID & "' name='" & sHiddenFieldID & "' type='hidden' value='" & sSelectedID & "' />"
            End If

            strHTML &= "</td>"
            ' --------------------------------------------------------------

            ' ------- Add Help Icon ----------------------------------------
            If showHelpIcon <> ShowMode.None Then
                strHTML &= "<td nowrap width='1%'>" _
                    & "<img id='img_" & strHelpFieldID & "' width='15' height='15' src='" & sHelpImageSource & "' " _
                    & " onclick='" & sOpenHelpJS & "' " _
                    & " style='cursor:pointer; visibility:" & IIf(showHelpIcon = ShowMode.Always, "visible", "hidden") & ";' />" _
                    & "</td>"
            End If
            ' --------------------------------------------------------------

            ' ------- Add Undo Icon ----------------------------------------
            If showHelpIcon <> ShowMode.None Then
                strHTML &= "<td nowrap width='1%'>" _
                    & "<img id='img_" & strHelpFieldID & "' width='15' height='15' src='" & sHelpImageSource & "' " _
                    & " onclick='" & sOpenHelpJS & "' " _
                    & " style='cursor:pointer; visibility:" & IIf(showHelpIcon = ShowMode.Always, "visible", "hidden") & ";' />" _
                    & "</td>"
            End If
            ' --------------------------------------------------------------

            ' ------- Finish Nested Table ----------------------------------
            strHTML &= "</tr></table>"
            ' --------------------------------------------------------------

            ' ------- Put a Border Around ----------------------------------
            strValue = "ShowHelpObject(this, " & Chr(34) & showBorder.ToString() & Chr(34) & ", " & Chr(34) & showHelpIcon.ToString() & Chr(34) & ", " _
                & " " & IIf(IsEnabled, "true", "false") & ", " & Chr(34) & "img_" & strHelpFieldID & "" & Chr(34) & ", " & Chr(34) & "img_" & strHelpFieldID & "UnDo" & Chr(34) & ", ##SHOW##)"

            strHTML = "<table cellspacing='0' cellpadding='0' valign='middle' border='0'><tr>" _
                & "<td nowrap style='border:" & IIf(showBorder = ShowMode.Always, "1pt solid silver", "0pt none transparent") & ";' " _
                & " onmouseover='" & Replace(strValue, "##SHOW##", "true") & "' onmouseout='" & Replace(strValue, "##SHOW##", "false") & "'>" _
                & strHTML & "</td></tr></table>"
            ' --------------------------------------------------------------

            Return strHTML

        End Function
#End Region

#Region "Gererate Valid TextBox Control"
        Public Function GetValidHTMLTextBox(ByVal strValidFieldID As String, ByVal sHiddenFieldID As String, ByVal strValidValue As String, _
                Optional ByVal inputType As InputType = InputType.Varchar, Optional ByVal response As Integer = 0, _
                Optional ByVal IsEnabled As Boolean = True, Optional ByVal IsMandatory As Boolean = False, _
                Optional ByVal iArrayIndex As Integer = 0, Optional ByVal IsHiddenRequired As Boolean = True, _
                Optional ByVal sOnBlurJS As String = "", _
                Optional ByVal showBorder As ShowMode = ShowMode.Always, Optional ByVal showImage As ShowMode = ShowMode.OnMouseOver, _
                Optional ByVal sWidth As String = "", Optional ByVal sClass As String = "") As String

            Dim strHTML, sImageSource, strValue As String

            ' ------- Initalize Variables ----------------------------------
            If Trim(sClass) = "" Then sClass = "questext2"
            sImageSource = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/file.gif"
            ' --------------------------------------------------------------

            ' ------- Build On Date Change JS ------------------------------
            If Trim(sOnBlurJS) = "" Then
                sOnBlurJS = "ValidateTextType(" & strValidFieldID & "," & Chr(34) & inputType.ToString() & Chr(34) & " ," & Chr(34) & sHiddenFieldID & Chr(34) & "," & iArrayIndex & ", " & IIf(IsMandatory, "1", "0") & "," & response & ")"
            End If

            If Trim(sOnBlurJS) <> "" Then sOnBlurJS = "onblur='javascript:" & sOnBlurJS & "'"

            ' --------------------------------------------------------------

            ' ------- Build Date Text HTML ---------------------------------
            strHTML = "<input type='text' id='" & strValidFieldID & "' name='" & strValidFieldID & "' maxlength='11' " _
                & " value='" & Trim(Replace(strValidValue, "'", "&#39;")) & "' " _
                & " " & IIf(IsEnabled, sOnBlurJS, " readonly ") & " " _
                & " class='InputNoBorder " & sClass & "' style='background-color: transparent; width:" & sWidth & "; margin-right: 2px;' />"
            ' --------------------------------------------------------------

            ' ------- Add Calendar Icon ------------------------------------
            'If IsEnabled Then
            '    strHTML &= "<img id='img_" & strValidFieldID & "' width='15' height='15' src='" & sImageSource & "' " _
            '        & " onclick='" & "" & "' " _
            '        & " style='cursor:pointer; visibility:" & IIf(showImage = ShowMode.Always, "visible", "hidden") & ";' />"
            'End If
            ' --------------------------------------------------------------

            ' ------- Add Hidden Field -------------------------------------
            If IsHiddenRequired Then
                strHTML &= "<input id='" & sHiddenFieldID & "' name='" & sHiddenFieldID & "' type='hidden' value='" & strValidValue & "' />"
            End If
            ' --------------------------------------------------------------

            ' ------- Put a Border Around ----------------------------------
            strValue = "ShowC1DatePickerObject(this, " & Chr(34) & showBorder.ToString() & Chr(34) & ", " & Chr(34) & showImage.ToString() & Chr(34) & ", " _
                & " " & IIf(IsEnabled, "true", "false") & ", " & Chr(34) & "img_" & strValidFieldID & "" & Chr(34) & ", ##SHOW##)"

            strHTML = "<table cellspacing='0' cellpadding='0' valign='middle' border='0'><tr>" _
                & "<td nowrap style='border:" & IIf(showBorder = ShowMode.Always, "1pt solid silver", "0pt none transparent") & ";' " _
                & " onmouseover='" & Replace(strValue, "##SHOW##", "true") & "' onmouseout='" & Replace(strValue, "##SHOW##", "false") & "'>" _
                & strHTML & "</td></tr></table>"
            ' --------------------------------------------------------------

            Return strHTML

        End Function
#End Region
#End Region

#Region " FILE UPLOADING, DOWNLOADING, ZIP AND UNZIP "
        '#Region "FOR ASP.NET / HTML / C1 FILE UPLOAD CONTROL"
        '        Public Sub UploadByUnzip(ByVal strPath As String, ByVal strOutputContentExtension As String, ByVal strDestFileName As String, _
        '                                Optional ByVal inpZipFile As Object = Nothing, _
        '                                Optional ByVal strFileName As String = "", _
        '                                Optional ByVal strInputContentType As String = "", _
        '                                Optional ByVal IsForExtract As Boolean = True)
        '            Try
        '                '----------------- Local Declaration and Initialization  -------------------------------------
        '                Dim strZipPath, strFileNameArr(), strFileContentType As String
        '                strPath = HttpContext.Current.Server.MapPath(strPath & "\")
        '                strFileNameArr = strDestFileName.Split("|")
        '                strFileContentType = "" : strZipPath = ""

        '                If TypeOf inpZipFile Is FileUpload Then
        '                    strZipPath = strPath & inpZipFile.FileName
        '                    strFileContentType = inpZipFile.PostedFile.ContentType
        '                    inpZipFile.PostedFile.SaveAs(strZipPath)
        '                ElseIf TypeOf inpZipFile Is HtmlInputFile Then
        '                    strZipPath = strPath & Path.GetFileName(inpZipFile.PostedFile.FileName)
        '                    strFileContentType = inpZipFile.PostedFile.ContentType
        '                    inpZipFile.PostedFile.SaveAs(strZipPath)
        '                ElseIf strFileName <> "" Then
        '                    strZipPath = strPath & strFileName
        '                    strFileContentType = strInputContentType
        '                End If

        '                '---------------------------------------------------------------------------------------------------------
        '                '----------------- File Uploading after Validation -------------------------------------------------------
        '                If strFileContentType = "application/x-zip-compressed" And IsForExtract Then
        '                    ExtractFiles(strZipPath, strPath, strOutputContentExtension, strFileNameArr)
        '                End If
        '            Catch ex As Exception

        '            End Try
        '            '---------------------------------------------------------------------------------------------------------
        '        End Sub
        '#End Region

#Region " Multi File Upload"
        Public Function Uploadify_Create(ByVal fileUploadId As String, ByVal strHeading As String, ByVal strButtonText As String, _
                                         Optional ByVal strFileTypeExts As String = "*.*", Optional ByVal IsAutoUpload As Boolean = True, _
                                         Optional ByVal IsMultiSelectable As Boolean = True, Optional ByVal showProgressBar As Boolean = True) As String
            Dim strHTML, strItemTemplate As String
            strHTML = "" : strItemTemplate = ""

            ' If IsNothing(Type.GetTypeFromProgID("ShockwaveFlash.ShockwaveFlash")) Then IsAutoUpload = False

            If Not showProgressBar Then
                ' style=" & Chr(34) & "position: absolute; bottom: 0;right: 0; width:500px;height:500px;" & Chr(34) & "
                strItemTemplate = "<div id=" & Chr(34) & "${fileID}" & Chr(34) & " class=" & Chr(34) & "uploadify-queue-item" & Chr(34) & ">\" & vbNewLine & _
                    "           <div class=" & Chr(34) & "cancel" & Chr(34) & ">\" & vbNewLine & _
                    "           <a href=" & Chr(34) & "javascript:$(\'#${instanceID}\').uploadify(\'cancel\', \'${fileID}\')" & Chr(34) & ">X</a>\" & vbNewLine & _
                    "           </div>\" & vbNewLine & _
                    "           <span class=" & Chr(34) & "fileName" & Chr(34) & ">${fileName} (${fileSize})</span><span class=" & Chr(34) & "data" & Chr(34) & "></span>\" & vbNewLine & _
                    "           </div>"
            End If
            '-- Script Area ----------------------------------------------------------
            strHTML &= "<style>" & vbNewLine & _
                " #fileQueue, #" & fileUploadId & "-queue{position: absolute; bottom: 0;right: 0; width:200px;} </style> "

            'strHTML &= "<style>" & vbNewLine & _
            '    " #fileUpload-queue{position: absolute; bottom: 0;right: 0;} </style> "

            'Due to 'Aw Snap' problem in Google Chrome version 40 following function is called under setTimeOut method 
            '$('#" & fileUploadId & "').uploadify({
            'changes done by mohit on 29 Jan 2015
            strHTML &= "<script type='text/javascript'>" & vbNewLine & _
                    "    var fList; " & vbNewLine & _
                    "       $(function () {" & vbNewLine & _
                    "          setTimeout(function () { $('#" & fileUploadId & "').uploadify({" & vbNewLine & _
                    "           swf:        '../uploadify/uploadify.swf'," & vbNewLine & _
                    "           uploader:    '../uploadify/Upload.ashx'," & vbNewLine & _
                    "           cancelImg:   '../Uploadify/cancel.gif'," & vbNewLine & _
                    "           buttonText:  '" & strButtonText & "'," & vbNewLine & _
                    "           fileTypeExts:  '" & strFileTypeExts & "'," & vbNewLine & _
                    "           auto: " & IsAutoUpload.ToString().ToLower() & "," & vbNewLine & _
                    "           multi    : " & IsMultiSelectable.ToString.ToLower() & "," & vbNewLine & _
                    "           height: 20," & vbNewLine & _
                    "           itemTemplate : '" & strItemTemplate & "'," & vbNewLine & _
                    "       onInit   : function(instance) {" & vbNewLine & _
                    "           fList= document.getElementById('tdfileList');" & vbNewLine & _
                    "       }," & vbNewLine & _
                    "       onSelect: function(file) {" & vbNewLine & _
                    "           //fList.innerHTML = fList.innerHTML + file.name + ',';" & vbNewLine & _
                    "       }," & vbNewLine & _
                    "       onUploadSuccess: function (file, data, response) {" & vbNewLine & _
                    "           if(Uploadify_SaveFilesAfterUpload) Uploadify_SaveFilesAfterUpload(file, data, response);" & vbNewLine & _
                    "       }," & vbNewLine & _
                    "       onUploadError: function(file, errorCode, errorMsg, errorString) {" & vbNewLine & _
                    "           if(Uploadify_onUploadError) Uploadify_onUploadError(file, errorCode, errorMsg, errorString);" & vbNewLine & _
                    "       }," & vbNewLine & _
                    "       onQueueComplete: function(queueData) {" & vbNewLine & _
                    "           if(Uploadify_onAllComplete) Uploadify_onAllComplete(queueData.uploadsSuccessful);" & vbNewLine & _
                    "       }," & vbNewLine & _
                    "           queueSizeLimit : 999," & vbNewLine

            If showProgressBar Then strHTML &= "   queueID: 'fileQueue'," & vbNewLine

            strHTML &= "        });},0)" & vbNewLine & _
                    "   })" & vbNewLine

            strHTML &= "   function btnUpload_onclick() {" & vbNewLine & _
                      "       $('#" & fileUploadId & "').uploadify('upload', '*');" & vbNewLine & _
                      "       //tdfileList.innerHTML =''; " & vbNewLine & _
                      "   }" & vbNewLine

            strHTML &= "   function btnCancel_onclick() {" & vbNewLine & _
                     "       $('#" & fileUploadId & "').uploadify('cancel', '*');" & vbNewLine & _
                     "       //tdfileList.innerHTML =''; " & vbNewLine & _
                     "   }" & vbNewLine & _
                     " </script>"

            'strHTML &= "   function btnUpload_onclick() {" & vbNewLine & _
            '                      "       if (hasFlash) { $('#" & fileUploadId & "').uploadify('upload', '*'); }" & vbNewLine & _
            '                      "       else { " & vbNewLine & _
            '                      "         var objUploader = GetObjectByID('" & fileUploadId & "');" & vbNewLine & _
            '                      "         alert(upFile[0].name);" & vbNewLine & _
            '                      "         var jsFile = $('#" & fileUploadId & "');" & vbNewLine & _
            '                      "         var fileData = jsFile.prop('files');   // Getting the properties of file from file field" & vbNewLine & _
            '                      "         var formData = new window.FormData();                  // Creating object of FormData class" & vbNewLine & _
            '                      "         formData.append('Filedata', objUploader);" & vbNewLine & _
            '                      "         CalluploaderHandler(formData);" & vbNewLine & _
            '                      "       }" & vbNewLine & _
            '                      "       " & vbNewLine & _
            '                      "       " & vbNewLine & _
            '                      "       //tdfileList.innerHTML =''; " & vbNewLine & _
            '                      "   }" & vbNewLine

            'strHTML &= "        function CalluploaderHandler(formData) { " & vbNewLine & _
            '        "               $.ajax({" & vbNewLine & _
            '        "               type: 'POST'," & vbNewLine & _
            '        "               url: '../Uploadify/Upload.ashx'," & vbNewLine & _
            '        "               data: formData," & vbNewLine & _
            '        "               fileObjName: 'Filedata'," & vbNewLine & _
            '        "               ContentType: 'application/json; charset=utf-8'," & vbNewLine & _
            '        "               success : OnComplete, " & vbNewLine & _
            '        "               error: OnFail," & vbNewLine & _
            '        "               });" & vbNewLine & _
            '        "               return false;" & vbNewLine & _
            '        "           }" & vbNewLine & _
            '        "           function OnComplete(result) { alert('Success');" & vbNewLine & _
            '        "           if(Uploadify_SaveFilesAfterUpload) Uploadify_SaveFilesAfterUpload(file, data, response);}" & vbNewLine & _
            '        "           function OnFail(result){   alert('Request failed');}" & vbNewLine


            '--------------------------------------------------------------------------

            '-------------------------------- HTML Controls ---------------------------
            strHTML &= "<table id='tblUploadfy' name='tblUploadfy' style='width: 100%;' border='0' cellpadding='0' cellspacing='0'>" & vbNewLine & _
                       "  <tr>" & vbNewLine & _
                       "    <td nowrap width='2%' align='left' valign='middle' class='questext2 Bold ElevenPX'>&nbsp;" & strHeading & "&nbsp;</td>" & vbNewLine & _
                       "    <td nowrap width='32%' align='left' valign='middle' class='questext2 Bold ElevenPX'>&nbsp;</td>" & vbNewLine & _
                       "    <td nowrap width='32%' align='left' valign='middle' class='questext2 Bold ElevenPX'>&nbsp;</td>" & vbNewLine & _
                       "    <td nowrap width='32%' align='left' valign='middle' class='questext2 ElevenPX'>&nbsp;" & vbNewLine & _
                       "      <input id='" & fileUploadId & "' type ='file' runat='server' />" & vbNewLine & _
                       "    &nbsp;&nbsp;</td>" & vbNewLine

            strHTML &= "    <td id='tdBtnUpload' name='tdBtnUpload' nowrap width='1%' align='left' valign='middle' class='questext2 ElevenPX' style='" & IIf(IsAutoUpload, "display:none;", "") & "' >&nbsp;" & vbNewLine & _
                       "        <input id='btnUpload' type='button' value='Upload' onclick='return btnUpload_onclick()' runat='server' />" & vbNewLine & _
                       "    &nbsp;</td>" & vbNewLine

            'If Not showProgressBar And Not IsAutoUpload Then
            '    strHTML &= "        <td nowrap width='1%' align='left' valign='middle' class='questext2 ElevenPX'>&nbsp;" & vbNewLine & _
            '               "            <input id='btnCancel' type='button' value='Cancel' onclick='return btnCancel_onclick()' runat='server'/>" & vbNewLine & _
            '               "     &nbsp;</td>" & vbNewLine
            'End If
            strHTML &= "    <td nowrap width='1%' align='left' valign='middle' class='questext2 ElevenPX'>&nbsp;&nbsp;</td>" & vbNewLine
            strHTML &= "    </tr>" & vbNewLine & _
                       "</table>" & vbNewLine

            strHTML &= "<div id='fileQueue' style='display:" & IIf(showProgressBar, "block", "none") & "' ></div>" & vbNewLine
            '--------------------------------------------------------------------------
            'strHTML &= "<script type='text/javascript'>" & vbNewLine & _
            '           "       if (!hasFlash) SetAttributeByID('tdBtnUpload','','display','');" & vbNewLine & _
            '           "</script>"

            Return strHTML
        End Function

        Public Function Uploadify_RenameFilesAfterUpload(ByVal strSourceFileName As String, ByVal strDestPath As String, ByVal strDestFileNames As String, Optional ByVal DeleteTempFile As Boolean = True) As String
            Dim strSourcePath, strDestFullPath As String

            strSourcePath = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationCommunityRoot) & "Temp\" & strSourceFileName
            strDestFullPath = strDestPath & strDestFileNames

            System.IO.File.Copy(strSourcePath, strDestFullPath, True)
            If DeleteTempFile Then
                System.IO.File.Delete(strSourcePath)
            End If
            Return "Success"
        End Function

        Public Function Uploadify_DeleteFilesAfterUpload(ByVal strFileName As String) As String
            Dim strSourcePath As String
            strSourcePath = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationCommunityRoot) & "Temp\" & strFileName
            File.Delete(strSourcePath)
            Return "Success"
        End Function

#End Region

#Region "Generate PIHDRID "
        Public Function GenerateNewPIHdrID(ByVal Table As String, Optional ByVal PrimaryField As String = "PIHdrID") As String
            Dim ds As New DataSet
            ds = CommonFxn.GetData("select ISNULL(MAX(" & PrimaryField & "),'') from " & Table & " where Substring(" & PrimaryField & ",1,3) ='" & CommonFxn.ApplicationValues.Item("Location") & "'")
            GenerateNewPIHdrID = CommonFxn.ApplicationValues.Item("Location") & Right("0000000000" & (Val(Mid(ds.Tables(0).Rows(0).Item(0), CommonFxn.ApplicationValues.Item("Location").Length + 1)) + 1), 10 - CommonFxn.ApplicationValues.Item("Location").Length)
        End Function
#End Region

        '#Region "EXTRACT FILE"
        '        Public Sub ExtractFiles(ByVal strZipPath As String, ByVal strPath As String, ByVal strOutputContentExtension As String, ByVal strFileNameArr() As String)

        '            Dim strOutFileExtn, strFileSource, strFileDest As String
        '            Dim intFileIndex As Integer = 0

        '            Using zip1 As Ionic.Zip.ZipFile = Ionic.Zip.ZipFile.Read(strZipPath)
        '                For Each entry As Ionic.Zip.ZipEntry In zip1.Entries

        '                    strOutFileExtn = Replace(Path.GetExtension(entry.FileName), ".", "")
        '                    If Not entry.IsDirectory And InStr(strOutputContentExtension, strOutFileExtn) > 0 Then
        '                        strFileSource = strPath & entry.FileName
        '                        strFileDest = strPath & strFileNameArr(intFileIndex) & "." & strOutFileExtn
        '                        entry.Extract(HttpContext.Current.Server.MapPath("Images"), Ionic.Zip.ExtractExistingFileAction.OverwriteSilently)
        '                        File.Copy(strFileSource, strFileDest, True)
        '                        File.Delete(strFileSource)
        '                        intFileIndex = intFileIndex + 1
        '                    End If

        '                Next
        '            End Using
        '            File.Delete(strZipPath)
        '        End Sub
        '#End Region

        '#Region "ZIP FILE"
        '        Public Sub ZipFiles(ByVal strSourcePath As String, ByVal strDestPath As String, Optional ByVal IsDownload As Boolean = True)

        '            Dim zip As New Ionic.Zip.ZipFile
        '            Dim directory As New DirectoryInfo(strSourcePath)

        '            '---------------------- Get File Name from Path ---------------------------------
        '            Dim strFileName As String
        '            strFileName = Path.GetFileName(strSourcePath)
        '            '--------------------------------------------------------------------------------

        '            If strFileName = "" Then 'If Directory is passed for Zipping
        '                Dim files() As FileInfo = directory.GetFiles()
        '                For intLoop As Integer = 0 To files.Length - 1
        '                    zip.AddFile(files(intLoop).FullName)
        '                Next
        '            Else 'If File is passed for Zipping
        '                zip.AddFile(strSourcePath)
        '            End If

        '            zip.Save(HttpContext.Current.Server.MapPath(strDestPath))

        '            If IsDownload Then 'If Zip file is to be download
        '                DownloadFiles(strDestPath, "application/zip")
        '            End If

        '        End Sub
        '#End Region

        '#Region "DOWNLOAD FILE"
        '        Protected Sub DownloadFiles(ByVal strFilePath As String, ByVal strContextType As String)
        '            HttpContext.Current.Response.Clear()
        '            HttpContext.Current.Response.BufferOutput = False
        '            HttpContext.Current.Response.ContentType = strContextType
        '            HttpContext.Current.Response.AddHeader("content-disposition", "attachment; filename=" + Path.GetFileName(strFilePath))
        '            HttpContext.Current.Response.WriteFile(HttpContext.Current.Server.MapPath(strFilePath))
        '            HttpContext.Current.Response.End()
        '        End Sub
        '#End Region
#End Region

#Region " FILE AVAILABILITY "
        Public Function getFileAvailability(ByVal strFileWithPath As String) As Boolean
            Try
                Using stream As Stream = New FileStream(strFileWithPath, FileMode.Open)
                    Return True
                End Using
            Catch ex As Exception
                Return False
            End Try
        End Function
#End Region

#Region "EMail Sending Log Common Function"
        'Added By Deepak(08June2015)
        Public Function EmailSendingLog(ByVal IsMailStatus As Integer, ByVal sModuleType As String, ByVal sModuleDesc As String, ByVal sEMailID As String, ByVal sSubject As String, Optional ByVal sAssoHdrID As String = "", Optional ByVal sAssoAddressID As String = "", Optional ByVal sAssoContactID As String = "", Optional ByVal sUserMasterID As String = "", Optional ByVal sKeyRowID As String = "", Optional ByVal sBody As String = "", Optional ByVal IsAttachment As Integer = 0, Optional ByVal sAttachmentType As String = "", Optional ByVal sSenderID As String = "") As Integer
            Dim strQry, strNewRowID As String

            'DataBase Connect-----------------------------------------------------------
            If CommonFxn.ExecuteQuery("Begin Tran") < 0 Then
                'ErrorCode2Msg("Could not connect to Database, Contact Administrator!!!")
                Return 1
            End If
            sModuleType = sModuleType.Replace("_", "")
            strNewRowID = CommonFxn.GenerateNewID("EMailSendingLog")
            strQry = "Insert Into EMailSendingLog(pRowID,LocID,ModuleType,ModuleDesc,KeyRowID,AssoHdrID,AssoAddressID,AssoContactID,UserMasterID,EMailID,Subject,Body,IsAttachment,AttachmentType,SenderID,Status,SentUserID,SentDt,recEnable)"
            strQry &= "Values('" & strNewRowID & "','" & CommonFxn.ApplicationValues.Item("Location") & "','" & sModuleType & "','" & sModuleDesc & "', " & _
                "'" & sKeyRowID & "'," & _
                "" & IIf(sAssoHdrID <> "", "'" & sAssoHdrID & "'", "NULL") & "," & _
                "" & IIf(sAssoAddressID <> "", "'" & sAssoAddressID & "'", "NULL") & "," & _
                "" & IIf(sAssoContactID <> "", "'" & sAssoContactID & "'", "NULL") & "," & _
                "" & IIf(sUserMasterID <> "", "'" & sUserMasterID & "'", "NULL") & "," & _
                "'" & sEMailID & "'," & _
                "'" & sSubject & "'," & _
                "'" & sBody & "'," & _
                "" & IsAttachment & "," & _
                "'" & sAttachmentType & "'," & _
                "'" & sSenderID & "'," & _
                "" & IsMailStatus & "," & _
                "'" & CommonFxn.User.ID & "'," & _
                "GetDate(),1) "

            If CommonFxn.ExecuteQuery(strQry, strNewRowID, "Insertion", "EMailSendingLog") < 0 Then
                CommonFxn.ExecuteQuery("Rollback Tran")
                Return 2
            End If
            CommonFxn.ExecuteQuery("Commit Tran")
            Return 0
        End Function
#End Region

#Region "Page Header/Footer"
        Public Sub GetPageHeader(ByVal sPageID As String, ByVal blnHeaderType As Boolean, ByVal blnTBType As Boolean, ByVal iTBLeftColSpan As Integer, ByVal iTBRightColSpan As Integer, Optional ByVal sLeftHTML As String = "", Optional ByVal sRightHTML As String = "")
            Dim strValue, strValue1, strWidth, strHeight, arrInfo() As String : Dim blnBuyerEaseLogo As Boolean
            Dim iTBColSpan As Int16 = iTBLeftColSpan + iTBRightColSpan
            Dim dtLinks As DataTable
            If blnHeaderType Then
                HttpContext.Current.Response.Write("<tr class='GroupHead' height='26'>")
                HttpContext.Current.Response.Write("<td nowrap align='left' colspan='" & iTBLeftColSpan & "'><a id='Top' class='GroupHead'>&nbsp;" & sLeftHTML & "</a></td>")
                HttpContext.Current.Response.Write("<td noWrap align='right' colspan='" & iTBRightColSpan & "'>")
                HttpContext.Current.Response.Write(sRightHTML)
                HttpContext.Current.Response.Write("</td>")
                HttpContext.Current.Response.Write("</tr>")
                Exit Sub
            End If

            If blnTBType Then
                HttpContext.Current.Response.Write("<table cellspacing='0' cellpadding='1' border='0' width='100%'>")
                HttpContext.Current.Response.Write("<tr>")
                HttpContext.Current.Response.Write("<td width='100%'  align='right' valign='Top'> ")
            Else
                HttpContext.Current.Response.Write("<tr>")
                HttpContext.Current.Response.Write("<td colspan='" & iTBColSpan & "' align='right' valign='bottom'>")
            End If

            HttpContext.Current.Response.Write("<table width='100%' border='0' cellpadding='0' cellspacing='0' class='LogoHdrTbl'>")
            HttpContext.Current.Response.Write("<tr>")
            ' -- Format Left Top (Header) - Logo Image Start--------------------------------------------
            HttpContext.Current.Response.Write("<td width='7%' rowspan='2' align='left' valign='bottom'>")

            strValue = "" : strValue1 = "" : strWidth = "148" : strHeight = "42"
            dtLinks = GetNavConfigData("01", "02")
            If dtLinks.Rows.Count > 0 Then
                If dtLinks.Rows(0).Item("IsURLChanged") > 0 Then
                    strValue1 = "javascript:LoadLink(91," & Chr(34) & dtLinks.Rows(0).Item("URLDescr") & Chr(34) & ")"
                Else
                    strValue1 = dtLinks.Rows(0).Item("URLDescr")
                End If
                '100 In Case Show Header Footer
                strValue1 = "javascript:LoadLink(100," & Chr(34) & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & Chr(34) & ")"
                arrInfo = dtLinks.Rows(0).Item("AddOnInfo").Split("|")
                Try
                    strValue = arrInfo(0).Split("~")(2)
                    strWidth = arrInfo(1).Split("~")(2)
                    strHeight = arrInfo(2).Split("~")(2)
                Catch ex As Exception
                End Try
                If Trim(strValue) <> "" And UCase(Trim(strValue.Split(".")(0))) = "HOMEIMG" & "02" Then
                    strValue = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationOutput) _
                        & "" & Trim(strValue)
                Else
                    strValue = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationPath) _
                        & "sysImages\HomeImages\" & Trim(strValue)
                End If
            End If
            If Trim(strValue) <> "" Then
                strValue = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & _
                    "/ImageThumb/frmThumbNail.aspx?ImageName=" & Replace(strValue, "/", "!~|") & _
                    "&Width=" & strWidth & "&Height=" & strHeight & ""
                HttpContext.Current.Response.Write("<img style='cursor: pointer; margin-bottom:2px' " & IIf(Trim(strValue1) <> "", " onclick='" & Replace(strValue1, "'", "&#39;") & "' ", "") & " src='" & strValue & "' hspace='0' vspace='0'>")
            Else
                HttpContext.Current.Response.Write("&nbsp;")
            End If
            HttpContext.Current.Response.Write("</td>")
            ' -- Format Left Top (Header) - Logo Image End--------------------------------------------

            'Center Part Start
            HttpContext.Current.Response.Write("<td rowspan='2' align='right' valign='bottom'>")
            HttpContext.Current.Response.Write("</td>")
            'Center Part End

            'Right Start
            blnBuyerEaseLogo = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~02~74")) = 0
            HttpContext.Current.Response.Write("<td align='right' width='3%' rowspan='2' valign='bottom'>")
            If blnBuyerEaseLogo Then
                strValue = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationPath) _
                          & "sysImages\HomeImages\BuyereaseLogo.gif"
                If Trim(strValue) <> "" Then
                    strValue = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & _
                        "/ImageThumb/frmThumbNail.aspx?ImageName=" & Replace(strValue, "/", "!~|") & _
                        "&Width=170&Height=170"
                    HttpContext.Current.Response.Write("<img style='cursor: pointer; margin-bottom:2px' src='" & strValue & "' Onclick=javascript:window.open('http://www.BuyerEase.com') hspace='0' vspace='0'>")
                Else
                    HttpContext.Current.Response.Write("&nbsp;")
                End If
            End If
            HttpContext.Current.Response.Write("</td>")
            'Right End

            HttpContext.Current.Response.Write("</tr>")
            HttpContext.Current.Response.Write("</table>")

            HttpContext.Current.Response.Write("</td></tr>")

            'Menu Strip Start
            If sPageID <> "NOMENU" Then
                HttpContext.Current.Response.Write("<tr>")
                HttpContext.Current.Response.Write("<td colspan='" & iTBColSpan & "' align='left' valign='middle' class='CommonHeader SmallCaps'>")
                HttpContext.Current.Response.Write("<div style='float:left;text-valign:middle;'>" & sLeftHTML & "</div>")
                HttpContext.Current.Response.Write("<div style='float:right;text-valign:middle;'>" & sRightHTML & "</div>")
                HttpContext.Current.Response.Write("</td>")
                HttpContext.Current.Response.Write("</tr>")
            End If
            'Menu Strip End

            If blnTBType Then HttpContext.Current.Response.Write("</table")
        End Sub
        Public Sub GetPageFooter(ByVal sPageID As String, ByVal blnHeaderType As Boolean, ByVal blnTBType As Boolean, ByVal iTBLeftColSpan As Integer, ByVal iTBRightColSpan As Integer, Optional ByVal sLeftHTML As String = "", Optional ByVal sRightHTML As String = "")
            Dim iTBColSpan As Int16 = iTBLeftColSpan + iTBRightColSpan
            If blnHeaderType Then
                HttpContext.Current.Response.Write(" <table cellpadding='0' cellspacing='0' width='100%' border='0'>")
                HttpContext.Current.Response.Write("<tr><td colspan='2' class='NinePx'>&nbsp;</td></tr>")
                HttpContext.Current.Response.Write("<tr>")
                HttpContext.Current.Response.Write("<td class='BorderPageBottom silver XXSmall Italic' height='20'>&nbsp;" & sLeftHTML & "&nbsp;</td>")
                HttpContext.Current.Response.Write("<td class='BorderPageBottom silver XXSmall Italic' align=right>")
                HttpContext.Current.Response.Write(sRightHTML)
                HttpContext.Current.Response.Write("</td>")
                HttpContext.Current.Response.Write("</tr>")
                HttpContext.Current.Response.Write("</table>")
                Exit Sub
            End If


            If blnTBType Then
                HttpContext.Current.Response.Write("<table cellspacing='0' cellpadding='1' border='0' width='100%'>")
                HttpContext.Current.Response.Write("<tr>")
                HttpContext.Current.Response.Write("<td width='100%'  align='right' valign='Top' class='FooterCommon'> ")
            Else
                HttpContext.Current.Response.Write("<tr>")
                HttpContext.Current.Response.Write("<td colspan='" & iTBColSpan & "' align='right' valign='bottom' class='FooterCommon'>")
            End If
            HttpContext.Current.Response.Write("<div class='FooterSection'><div class='FooterLeft'>")
            HttpContext.Current.Response.Write(sLeftHTML)
            HttpContext.Current.Response.Write("</div>")
            HttpContext.Current.Response.Write("<div class='FooterRight'>")
            HttpContext.Current.Response.Write(sRightHTML)
            HttpContext.Current.Response.Write("</div>")

            HttpContext.Current.Response.Write("<div class='clear'></div>")
            HttpContext.Current.Response.Write("</div></div>")


            ' -- Format Left Bottom - Copyright ---------------------
            HttpContext.Current.Response.Write("<div class='FooterBase'>")

            HttpContext.Current.Response.Write(Chr(169) & "2006&nbsp;")
            HttpContext.Current.Response.Write("<a href='javascript:LoadLink(91," & Chr(34) & Trim(CommonFxn.SystemValues.Item("ProductURL")) & Chr(34) & ")' " _
                & " >" & Trim(CommonFxn.SystemValues.Item("ProductName")) & "</a>")
            HttpContext.Current.Response.Write(". All rights reserved.&nbsp;")
            HttpContext.Current.Response.Write("</div>")
            ' -- Format Left Bottom - Copyright ---------------------


            HttpContext.Current.Response.Write("</td>")
            HttpContext.Current.Response.Write("</tr>")
            If blnTBType Then
                HttpContext.Current.Response.Write("</table>")
            End If

        End Sub
#End Region

#Region "BuyerLoginFunction"
        Public Function BuyerLoginHTML(ByVal sPageAjaxObj As String, Optional ByVal RedirectURL As String = "", Optional ByVal sParam As String = "") As String
            Dim sHtml As String
            sHtml = "<div id='login-box' class='login-popup BuyerLogin'>"
            sHtml &= " <a href='#' class='close'>"
            sHtml &= " <img src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/cancel.png" & "' class='btn_close' title='Close Window' alt='Close' />"
            sHtml &= "</a>"
            sHtml &= "<form method='post' class='signin' action='#'>"
            sHtml &= " <table>"

            sHtml &= "<tr>"
            sHtml &= "<td>"
            sHtml &= " <label class='username'>"
            sHtml &= "<span>Username Or Email</span><br />"
            sHtml &= "<input id='txtUserID_c1' name='txtUserID_c1' value='' type='text' autocomplete='on' placeholder='Username' /> </label>"
            sHtml &= "</td>"
            sHtml &= "<td><span id='UError' name='UError' style='display:none; color:Red; font-size:10px;'>*</span> </td>"
            sHtml &= "</tr>"

            sHtml &= "<tr>"
            sHtml &= "<td>"
            sHtml &= "<label class='password'><span>Password</span><br />"
            sHtml &= " <input id='txtPswd_c1' name='txtPswd_c1' value='' type='password' placeholder='Password' /> </label>"
            sHtml &= "</td>"
            sHtml &= "<td><span  id='PError'  name='PError' style='display:none; color:Red;'>*</span> </td>"
            sHtml &= "</tr>"

            sHtml &= "<tr>"
            sHtml &= "<td align='right'>"
            sHtml &= " <input name='btnLogin_btn' id='btnLogin_btn' type='submit' class='submit btnSignIn' value='Sign in' accessKey='C' onclick='return BuyurLogin();' />"
            sHtml &= "</td>"
            sHtml &= "<td></td>"

            sHtml &= "</tr>"
            sHtml &= "</table>"
            sHtml &= " <br />"
            sHtml &= "<center>"
            sHtml &= " <div id='ErrorDiv' name='ErrorDiv'  style='color:Red; width:200px; display:none;font-size:10px'><br /></div>"
            sHtml &= "<a class='forgot' onclick='javascript:OpenBuyerLoginURL(1);'>Forgot your password?</a>"
            sHtml &= "<br />  <br />"
            sHtml &= "<a class='SignUp' onclick='javascript:OpenBuyerLoginURL(2);'>Sign Up?</a>"
            sHtml &= " </center>"
            sHtml &= ""
            sHtml &= " </form>"
            sHtml &= " </div>"
            sHtml &= "<a href='#login-box' id='SignIn' name='SignIn' class='login-window' style='height:0px;width:0px;'></a>"
            sHtml &= "" & vbNewLine
            sHtml &= "<script type='text/javascript'>" & vbNewLine
            sHtml &= BuyerLoginScript(sPageAjaxObj, RedirectURL, sParam)
            sHtml &= "</script>" & vbNewLine
            Return sHtml
        End Function

        Public Function BuyerLoginScript(ByVal sPageAjaxObj As String, Optional ByVal RedirectURL As String = "", Optional ByVal sParam As String = "") As String
            Dim Script As String
            Script = "  function OpenBuyerLoginURL(type) {  " & vbNewLine
            Script &= "  var sParam = '" & sParam & "'; " & vbNewLine
            Script &= "  var url = '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "'; " & vbNewLine
            Script &= "  if (type == 1) { " & vbNewLine
            Script &= " OpenFormParamEx(url + '/Helps/ForgotPassword.aspx', sParam, '_blank','toolbar=no, status=yes, scrollbars=yes, left=200, width=400, height=300', 0); " & vbNewLine
            Script &= " } " & vbNewLine
            Script &= " else if (type == 2) { " & vbNewLine
            Script &= "  OpenFormParamEx(url + '/Buyer/EnquryFrm.aspx', sParam, '', '', 2); " & vbNewLine
            Script &= " } " & vbNewLine
            Script &= "  }  " & vbNewLine
            Script &= "" & vbNewLine
            Script &= " function BuyurLogin() { " & vbNewLine
            Script &= "  var sParam = '" & sParam & "'; " & vbNewLine
            Script &= "  var url = '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "'; " & vbNewLine
            Script &= " var UName = document.getElementById('txtUserID_c1').value; " & vbNewLine
            Script &= " var UPassword = document.getElementById('txtPswd_c1').value; " & vbNewLine
            Script &= " var Error = document.getElementById('ErrorDiv'); " & vbNewLine
            Script &= " if (UName.trim() == '' || UPassword.trim() == '') { " & vbNewLine
            Script &= " var UError = document.getElementById('UError'); " & vbNewLine
            Script &= "  var PError = document.getElementById('PError'); " & vbNewLine
            Script &= " if (UName.trim() == '' && UPassword.trim() == '') {" & vbNewLine
            Script &= "  UError.style.display = 'block'; " & vbNewLine
            Script &= " PError.style.display = 'block'; " & vbNewLine
            Script &= " } " & vbNewLine
            Script &= " else if (UName.trim() == '') { " & vbNewLine
            Script &= " UError.style.display = 'block'; " & vbNewLine
            Script &= "  PError.style.display = 'none'; " & vbNewLine
            Script &= " } " & vbNewLine
            Script &= " else { " & vbNewLine
            Script &= "  UError.style.display = 'none'; " & vbNewLine
            Script &= " PError.style.display = 'block'; " & vbNewLine
            Script &= " } " & vbNewLine
            Script &= "  return false; " & vbNewLine
            Script &= "  } " & vbNewLine
            Script &= " var RLogin = getInteger(" & sPageAjaxObj & ".BuyerLogin(UName, UPassword).value); " & vbNewLine
            Script &= "  if (RLogin == 0) { " & vbNewLine
            Script &= "  var Page = '" & RedirectURL & "'; " & vbNewLine
            Script &= " OpenFormParamEx(url + Page, sParam, '', '', 2); " & vbNewLine
            Script &= " } " & vbNewLine
            Script &= " else if (RLogin == 1) { " & vbNewLine
            Script &= "  Error.style.display = 'block'; " & vbNewLine
            Script &= "  Error.innerHTML = 'Login Failed!! You have entered wrong UserID or Password.';" & vbNewLine
            Script &= "  return false; " & vbNewLine
            Script &= " } " & vbNewLine
            Script &= " else { " & vbNewLine
            Script &= "  OpenFormParamEx(url + '/DashBoardNav.aspx', sParam, '', '', 2); " & vbNewLine
            Script &= " } " & vbNewLine
            Script &= "" & vbNewLine
            Script &= "  return true; " & vbNewLine
            Script &= " } " & vbNewLine
            Script &= "" & vbNewLine
            Script &= " function ContentPageMethod() { " & vbNewLine
            Script &= "  var Sign = document.getElementById('SignIn'); " & vbNewLine
            Script &= "  if (Sign != undefined) { " & vbNewLine
            Script &= "  SignIn.click(); " & vbNewLine
            Script &= " return false; " & vbNewLine
            Script &= " } " & vbNewLine
            Script &= " } " & vbNewLine

            Return Script
        End Function
#End Region
    End Class

End Namespace

