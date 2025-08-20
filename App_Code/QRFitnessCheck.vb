Imports Microsoft.VisualBasic

Public Class QRFitnessCheck
    Private CommonFxn As CommonLayer.Common
    Public FrontObject As BuyerEaseBH.FrontCommon
    Private POFxn As POClass
    Public dtQRFitness As DataTable

    Dim strQRID, strQRPOItemHdrID As String
    Dim intMode, intOpenMode As Integer

    Public Sub New(ByVal objCommon As CommonLayer.Common, Optional ByVal objDic As DictionaryCaption = Nothing)
        CommonFxn = objCommon
        FrontObject = New BuyerEaseBH.FrontCommon(CommonFxn)
        'POFxn = New POClass(CommonFxn)
    End Sub

    Public Sub LoadQRFitnessDetails(ByVal iMode As Integer, ByVal sQRID As String, Optional ByVal sQRPOItemHdrID As String = "", _
                   Optional ByVal iActivityType As Integer = 0, Optional ByVal iOpenMode As Integer = 0, Optional ByVal bCheckPrint As Boolean = False)

        strQRID = sQRID : strQRPOItemHdrID = sQRPOItemHdrID
        intMode = iMode : intOpenMode = iOpenMode                   ' Open Mode:- 1~Header|0~Footer|6~Item Details 

        If Trim(strQRID) = "" Then Exit Sub
        If CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~51~95") > 0 Then Exit Sub
        Dim dsQRFitness As DataSet
        Dim strQry, strWhere As String

        ' ------------ Build Where ----------------------------------------
        strWhere = ""
        'strWhere &= " AND gm.numVal2 " & IIf(intOpenMode < 5, "<", ">") & " 5  "

        If iActivityType > 0 Then                                               ' iActivityType:- 0~None,1~InLine,2~Mid,3~Final,4~Prilim 
            strWhere &= " AND gm.numVal" & (iActivityType + 2) & " > 0  "
        End If

        If bCheckPrint Then
            strWhere &= " AND gm.numval7 > 0 AND QRFitness.IsApplicable > 0 "
        End If

        ' -----------------------------------------------------------------

        ' ------------ Load Saved Values ----------------------------------
        strQry = " SELECT ISNULL(QRFitness.pRowID,'') As pRowID, " & _
            "  QRFitness.QRFitnessCheckID As QRFitnessID, ISNULL(gm.MainDescr,'') As Name, " & _
            " ISNULL(gm.Abbrv,'') As Caption, ISNULL(gm.chrVal2,'') As OptionValue, " & _
            " ISNULL(gm.numVal1,0) As PromptType, ISNULL(gm.numVal2,0) As Position, " & _
            " " & _
            " ISNULL(QRFitness.IsApplicable,0) As IsApplicable, ISNULL(QRFitness.OptionSelected,0) As OptionSelected, " & _
            " ISNULL(QRFitness.Remarks,'') As Remarks, 0 As recDirty, ISNULL(gm.chrVal3,'0') As ImageRequired, ISNULL(QRFitness.Digitals,'') As Digitals " & _
            " " & _
            " FROM GenMst gm " & _
            " INNER JOIN QRPOItemFitnessCheck QRFitness on QRFitness.QRFitnessCheckID = gm.pGenRowID " & _
            " " & _
            " WHERE gm.GenId = '595' And QRFitness.QRHdrID = '" & Trim(strQRID) & "' " & _
            "    AND ISNULL(QRFitness.QRPOItemHdrID,'') = '" & IIf(intOpenMode < 5, "", Trim(strQRPOItemHdrID)) & "' " & strWhere
        ' -----------------------------------------------------------------

        ' ------------ Load Balance Parameters ----------------------------
        If intMode > 0 Then
            strQry &= "     UNION           " & _
                " SELECT '' As pRowID, " & _
                " gm.pGenRowID As QRFitnessID, ISNULL(gm.MainDescr,'') As Name, " & _
                " ISNULL(gm.Abbrv,'') As Caption, ISNULL(gm.chrVal2,'') As OptionValue, " & _
                " ISNULL(gm.numVal1,0) As PromptType, ISNULL(gm.numVal2,0) As Position, " & _
                " 0 As IsApplicable, 0 As OptionSelected, '' As Remarks, 0 As recDirty, '0' As ImageRequired, '' As Digitals " & _
                " FROM GenMst gm " & _
                " WHERE gm.GenId = '595' AND gm.recEnable = 1 " & strWhere & _
                "   AND gm.pGenRowID NOT IN ( SELECT QRFitness.QRFitnessCheckID FROM QRPOItemFitnessCheck QRFitness " & _
                "           WHERE QRFitness.QRFitnessCheckID = gm.pGenRowID AND QRFitness.QRHdrID = '" & Trim(strQRID) & "' " & _
                "               AND ISNULL(QRFitness.QRPOItemHdrID,'') = '" & IIf(intOpenMode < 5, "", Trim(strQRPOItemHdrID)) & "' " & _
                "          " & strWhere & " ) "

        End If
        ' -----------------------------------------------------------------
        strQry &= " ORDER BY Position Desc, QRFitnessID "

        dsQRFitness = CommonFxn.GetData(strQry)
        If IsNothing(dsQRFitness) OrElse dsQRFitness.Tables.Count < 1 Then Exit Sub
        dtQRFitness = dsQRFitness.Tables(0)
    End Sub

    Public Function DisplayQRFitnessDetails(Optional ByVal bCheckPrint As Boolean = False) As String
        Dim sHTML, strVal, strAnchor, arrOptionValue() As String
        Dim intLoop, iSr, iPosition, iApplicable As Integer
        Dim blnHasOptions As Boolean

        If IsNothing(dtQRFitness) OrElse dtQRFitness.Rows.Count < 1 Then Return ""

        sHTML = "<input type='hidden' id='hdQRFitness_SaveData' name='hdQRFitness_SaveData' value = '' /> "
        sHTML &= "<table cellspacing='0' cellpadding='0' width='100%' border='0'>"

        intLoop = 0 : iPosition = -1 : iSr = 0
        While intLoop < dtQRFitness.Rows.Count
            'If iPosition >= 0 And Val(dtQRFitness.Rows(intLoop).Item("Position")) <> iPosition Then
            '    iSr = 0
            '    sHTML &= "<tr><td nowrap colspan='6' class='BorderTop yellow questext2'>&nbsp;"
            '    If IsNothing(DicCapFxn) Then : sHTML &= "more parameters..."
            '    Else : sHTML &= DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~299")
            '    End If
            '    sHTML &= "&nbsp;</td></tr>"
            'End If
            iPosition = Val(dtQRFitness.Rows(intLoop).Item("Position"))
            iApplicable = Val(dtQRFitness.Rows(intLoop).Item("IsApplicable"))
            arrOptionValue = Split(Trim(dtQRFitness.Rows(intLoop).Item("OptionValue")), ")S(")
            If arrOptionValue.Length < 2 Then ReDim Preserve arrOptionValue(1)
            blnHasOptions = Trim(dtQRFitness.Rows(intLoop).Item("Caption")) <> "" And Trim(arrOptionValue(0)) <> ""
            strAnchor = "" : If intMode > 0 Then strAnchor = "<a class='questions' href='javascript:jsCallMasterForm(" & Chr(34) & "GEN_ENTRY" & Chr(34) & "," & Chr(34) & "595" & Chr(34) & "," & Chr(34) & "25" & Chr(34) & "," & Chr(34) & "301082000" & Chr(34) & "," & Chr(34) & dtQRFitness.Rows(intLoop).Item("QRFitnessID") & Chr(34) & ");'>"

            sHTML &= "<tr>" : iSr += 1
            sHTML &= "<td nowrap width='1%' align='right' valign='middle' class='BorderRight BorderBottom'>&nbsp;" & iSr & ".&nbsp;</td>"
            sHTML &= "<td nowrap width='1%' align='left' valign='middle' class='BorderRight BorderBottom'>&nbsp;"
            sHTML &= "" & strAnchor & " " & Trim(dtQRFitness.Rows(intLoop).Item("Name")) & "</a>&nbsp;"
            sHTML &= "<input type='hidden' id='hdQRFitness_ID_" & intLoop & "' name='hdQRFitness_ID_" & intLoop & "' value = '" & Trim(dtQRFitness.Rows(intLoop).Item("pRowID")) & "' /> "
            sHTML &= "<input type='hidden' id='hdQRFitness_QRFitnessID_" & intLoop & "' name='hdQRFitness_QRFitnessID_" & intLoop & "' value = '" & Trim(dtQRFitness.Rows(intLoop).Item("QRFitnessID")) & "' /> "
            sHTML &= "<input type='hidden' id='hdQRFitness_QRFitnessName_" & intLoop & "' name='hdQRFitness_QRFitnessName_" & intLoop & "' value = '" & FrontObject.FixJSText(Trim(dtQRFitness.Rows(intLoop).Item("Name"))) & "' /> "
            sHTML &= "</td>"

            '' Applicability
            sHTML &= "<td nowrap width='1%' align='left' valign='middle' class='BorderRight BorderBottom'>"
            If Val(dtQRFitness.Rows(intLoop).Item("PromptType")) < 1 Then
                sHTML &= "<input type='checkbox' id='chkQRFitness_IsApplicable_" & intLoop & "' name='chkQRFitness_IsApplicable_" & intLoop & "' value='1' " _
                    & " " & IIf(iApplicable > 0, "checked", "") & " " & IIf(intMode > 0, "", " disabled ") & " " _
                    & " onclick='javascript:QRFitness_OnApplicableChecked(" & intLoop & ", false)' />"
                sHTML &= "<a class='questext' " & IIf(intMode > 0, "", " disabled ") & " " _
                    & " href='javascript:QRFitness_OnApplicableChecked(" & intLoop & ", true)' >Applicable</a>"
                sHTML &= "<input type='hidden' id='hdQRFitness_IsApplicable_" & intLoop & "' name='hdQRFitness_IsApplicable_" & intLoop & "' value = '" & iApplicable & "' /> "
            Else
                sHTML &= FrontObject.BuildHTMLRadioList("Yes~1|No~0", "QRFitness_IsApplicable_" & intLoop, iApplicable, intMode > 0, "", _
                    "javascript:QRFitness_OnApplicableRadio(" & intLoop & ",##VALUE##)", True)
            End If
            sHTML &= "</td>"

            '' Caption
            sHTML &= "<td nowrap width='1%' nowrap align='right' valign='middle' class='BorderRight BorderBottom questext2'>&nbsp;&nbsp;&nbsp;"
            If blnHasOptions Then
                sHTML &= "<span class ='questext2' id='spnQRFitness_Caption_" & intLoop & "' name='spnQRFitness_Caption_" & intLoop & "' " _
                        & " style='" & IIf(iApplicable > 0, "", "display:none;") & "' >" _
                    & "" & Trim(dtQRFitness.Rows(intLoop).Item("Caption")) & ":&nbsp;</span>"
            End If
            sHTML &= "&nbsp;</td>"

            '' Combo
            sHTML &= "<td width='20%' nowrap align='left' valign='middle' class='BorderRight BorderBottom questext2'>"
            If blnHasOptions Then
                strVal = "javascript:SetComboBoxByID(" & Chr(34) & "cboQRFitness_Option_" & intLoop & "" & Chr(34) & "," & Chr(34) & "hdQRFitness_Option_" & intLoop & "" & Chr(34) & ")"
                sHTML &= FrontObject.BuildHTMLCombo(Trim(arrOptionValue(0)), "cboQRFitness_Option_" & intLoop, _
                    Trim(Val(dtQRFitness.Rows(intLoop).Item("OptionSelected"))), strVal, 0, intMode > 0, "95%", _
                    IIf(iApplicable > 0, "", "display:none;"))
                sHTML &= "<input type='hidden' id='hdQRFitness_Option_" & intLoop & "' name='hdQRFitness_Option_" & intLoop & "' value='" & Val(dtQRFitness.Rows(intLoop).Item("OptionSelected")) & "' /> "
                sHTML &= "<input type='hidden' id='hdQRFitness_OptionValidation_" & intLoop & "' name='hdQRFitness_OptionValidation_" & intLoop & "' value='" & Trim(arrOptionValue(1)) & "' /> "
            Else : sHTML &= "&nbsp;"
            End If
            sHTML &= "</td>"

            ' Image Count
            sHTML &= "<td nowrap class='Bold XXSmall BorderBottom' align='center' valign='middle' >"
            If Trim(dtQRFitness.Rows(intLoop).Item("Digitals")) <> "" Then
                sHTML &= "&nbsp;<a title='Show Images' class='AncHomePage' href=javascript:OpenImageBox('FitnessCheck','" & Trim(dtQRFitness.Rows(intLoop).Item("pRowID")) & "')>" & Trim(dtQRFitness.Rows(intLoop).Item("Digitals")).Split(",").Length & " " & "</a>&nbsp;"
            Else : sHTML &= "&nbsp;"
            End If
            sHTML &= "</td>"

            ' Upload Image Button
            sHTML &= "<td nowrap align='left' valign='middle' class='BorderRight BorderBottom questext2'>"
            If Not bCheckPrint AndAlso Trim(dtQRFitness.Rows(intLoop).Item("ImageRequired")) = "1" Then
                If Trim(dtQRFitness.Rows(intLoop).Item("pRowID")) <> "" AndAlso intMode > 0 Then
                    sHTML &= "<input type='button' class='InputButtonBorder XXSmall' id='btnUploadFitnessImg_" & intLoop & "' onclick=javascript:Upload_DigitalImages('FitnessCheck','" & Trim(dtQRFitness.Rows(intLoop).Item("pRowID")) & "','" & FrontObject.FixJSText(HttpUtility.UrlEncode(Trim(dtQRFitness.Rows(intLoop).Item("Name")))) & "') name='btnUploadFitnessImg_" & intLoop & "' value='Upload Image' />"
                End If
            End If
            sHTML &= "&nbsp;</td>"

            '' Remarks
            sHTML &= "<td width = '80%' nowrap align='left' valign='middle' class='BorderBottom'>&nbsp;"
            ' If blnHasOptions Then
            sHTML &= "<input type='text' id='txtQRFitness_Remarks_" & intLoop & "' name='txtQRFitness_Remarks_" & intLoop & "' " _
                & " " & IIf(intMode > 0, "", "readonly") & " " _
                & " value = " & Chr(34) & Trim(dtQRFitness.Rows(intLoop).Item("Remarks")) & Chr(34) & " " _
                & " class='InputBorder questext2' style='width:96%;' />"  '  " & IIf(iApplicable > 0, "", "display:none;") & "
            'Else : sHTML &= "&nbsp;"
            'End If
            sHTML &= "</td>"
            sHTML &= "</tr>"

            intLoop += 1
        End While
        sHTML &= "</table>"
        Return sHTML
    End Function

    Public Function SaveQRFitnessDetails() As Boolean
        If IsNothing(dtQRFitness) OrElse dtQRFitness.Rows.Count < 1 Then Return True

        Dim intLoop As Integer
        Dim strQry, strNewID As String
        For intLoop = 0 To dtQRFitness.Rows.Count - 1
            If Val(dtQRFitness.Rows(intLoop).Item("recDirty")) > 0 Then
                If Trim(dtQRFitness.Rows(intLoop).Item("pRowID")) = "" Then
                    strNewID = CommonFxn.GenerateNewID("QRPOItemFitnessCheck")
                    strQry = " INSERT INTO QRPOItemFitnessCheck (pRowID, LocID, QRHdrID, QRPOItemHdrID, " & _
                        "        QRFitnessCheckID, IsApplicable, OptionSelected, Remarks,  recEnable, recDirty, recAddDt, recDt, recAddUser, recUser)  " & _
                        " VALUES('" & strNewID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', '" & strQRID & "', " & _
                        " " & IIf(Trim(strQRPOItemHdrID) = "", "NULL", "'" & strQRPOItemHdrID & "'") & ",  " & _
                        " '" & Trim(dtQRFitness.Rows(intLoop).Item("QRFitnessID")) & "', " & _
                        " " & IIf(Val(dtQRFitness.Rows(intLoop).Item("IsApplicable")) <= 0, "NULL", Val(dtQRFitness.Rows(intLoop).Item("IsApplicable"))) & ",  " & _
                        " " & IIf(Val(dtQRFitness.Rows(intLoop).Item("OptionSelected")) <= 0, "NULL", Val(dtQRFitness.Rows(intLoop).Item("OptionSelected"))) & ",  " & _
                        " " & IIf(Trim(dtQRFitness.Rows(intLoop).Item("Remarks")) = "", "NULL", "'" & Replace(Trim(dtQRFitness.Rows(intLoop).Item("Remarks")), "'", "''") & "'") & ",  " & _
                        " 1, 1, getDate(), getdate(),'" & CommonFxn.User.ID & "','" & CommonFxn.User.ID & "')"
                Else
                    strNewID = Trim(dtQRFitness.Rows(intLoop).Item("pRowID"))
                    strQry = " UPDATE QRPOItemFitnessCheck SET " & _
                        "   IsApplicable = " & IIf(Val(dtQRFitness.Rows(intLoop).Item("IsApplicable")) <= 0, "NULL", Val(dtQRFitness.Rows(intLoop).Item("IsApplicable"))) & ",  " & _
                        "   OptionSelected = " & IIf(Val(dtQRFitness.Rows(intLoop).Item("OptionSelected")) <= 0, "NULL", Val(dtQRFitness.Rows(intLoop).Item("OptionSelected"))) & ",  " & _
                        "   Remarks = " & IIf(Trim(dtQRFitness.Rows(intLoop).Item("Remarks")) = "", "NULL", "'" & Replace(Trim(dtQRFitness.Rows(intLoop).Item("Remarks")), "'", "''") & "'") & ",  " & _
                        "   recDt=getdate(), recUser='" & CommonFxn.User.ID & "'  " & _
                        " WHERE pRowID = '" & strNewID & "' "
                End If
                If Trim(strQry) <> "" Then If CommonFxn.ExecuteQuery(strQry) < 0 Then Return False
            End If
        Next
        Return True
    End Function

    Public Function GetQRFitnessDetails() As Boolean
        If IsNothing(dtQRFitness) OrElse dtQRFitness.Rows.Count < 1 Then Return False

        Dim arrRow(), arrType(), sVal As String
        Dim intType As Integer
        Dim dr0() As DataRow
        Dim blnDirty As Boolean

        sVal = Trim(HttpContext.Current.Request("hdQRFitness_SaveData"))
        If Trim(sVal) = "" Then Return True

        arrType = Split(sVal, "|~!")
        If IsNothing(arrType) Then Return True
        blnDirty = False
        For intType = 0 To arrType.Length - 1
            arrRow = Split(arrType(intType), "!~|")
            If arrRow.Length < 5 Then ReDim Preserve arrRow(4)

            dr0 = dtQRFitness.Select("QRFitnessID = '" & Trim(arrRow(1)) & "'")
            If dr0.Length > 0 Then
                If Val(dr0(0).Item("IsApplicable")) <> Val(arrRow(2)) _
                        Or Val(dr0(0).Item("OptionSelected")) <> Val(arrRow(3)) _
                        Or Trim(dr0(0).Item("Remarks")) <> Trim(arrRow(4)) Then
                    dr0(0).Item("IsApplicable") = Val(arrRow(2))
                    dr0(0).Item("OptionSelected") = Val(arrRow(3))
                    dr0(0).Item("Remarks") = Trim(arrRow(4))
                    dr0(0).Item("recDirty") = 1
                    blnDirty = True
                End If
            End If
        Next
        Return blnDirty
    End Function

    Public Function jsQRFitnessScript() As System.Text.StringBuilder
        Dim sScript As New System.Text.StringBuilder

        ' ------------ On Applicable --------------------------------------
        sScript.Append("function QRFitness_OnApplicableChecked(iRow, bIsLabel) {" & vbNewLine)
        sScript.Append("    SetCheckBoxByID('chkQRFitness_IsApplicable_' + iRow +'','hdQRFitness_IsApplicable_' + iRow +'',bIsLabel);" & vbNewLine)
        sScript.Append("    QRFitness_IfApplicable(iRow);" & vbNewLine)
        sScript.Append("}" & vbNewLine)
        ' -----------------------------------------------------------------

        ' ------------ On Applicable --------------------------------------
        sScript.Append("function QRFitness_OnApplicableRadio(iRow, iSelected) {" & vbNewLine)
        sScript.Append("    SetRadioLabelByID('rdQRFitness_IsApplicable_' + iRow +'','hdQRFitness_IsApplicable_' + iRow +'',iSelected);" & vbNewLine)
        sScript.Append("    QRFitness_IfApplicable(iRow);" & vbNewLine)
        sScript.Append("}" & vbNewLine)
        ' -----------------------------------------------------------------

        ' ------------ Show Objects ---------------------------------------
        sScript.Append("function QRFitness_IfApplicable(iRow) {" & vbNewLine)
        sScript.Append("    var IsAppliable = getNumeric(GetValueByID('hdQRFitness_IsApplicable_' + iRow +'')) > 0;" & vbNewLine)
        sScript.Append("    SetAttributeByID('spnQRFitness_Caption_' + iRow +'', '', 'display', (IsAppliable ? '' : 'none'));" & vbNewLine)
        sScript.Append("    SetAttributeByID('cboQRFitness_Option_' + iRow +'', '', 'display', (IsAppliable ? '' : 'none'));" & vbNewLine)
        ' sScript.Append("    SetAttributeByID('txtQRFitness_Remarks_' + iRow +'', '', 'display', (IsAppliable ? '' : 'none'));" & vbNewLine)
        sScript.Append("}" & vbNewLine)
        ' -----------------------------------------------------------------

        ' ------------ Save Values  ---------------------------------------
        sScript.Append("function QRFitness_SaveData(iStatus) { // 1 - Accept; 7 - Reject" & vbNewLine)
        sScript.Append("    var i, str = '', sRtn = '', strFldSep = '!~|', iApplicable = 0, iOption = 0, sRemarks = '', iValidation, aValidation;" & vbNewLine)

        If Not IsNothing(dtQRFitness) AndAlso dtQRFitness.Rows.Count > 0 Then
            sScript.Append("    for(i=0;i< " & dtQRFitness.Rows.Count & "; i++) {" & vbNewLine)
            sScript.Append("        iApplicable = getNumeric(GetValueByID('hdQRFitness_IsApplicable_' + i));" & vbNewLine)
            sScript.Append("        iOption =  getNumeric(GetValueByID('hdQRFitness_Option_' + i));" & vbNewLine)
            sScript.Append("        sRemarks =  allTrim(GetValueByID('txtQRFitness_Remarks_' + i));" & vbNewLine)
            sScript.Append("        if(iApplicable < 1) { iOption = 0; /* sRemarks = ''; */} " & vbNewLine)

            sScript.Append("        if(iStatus > 0 && iApplicable > 0) { " & vbNewLine)
            sScript.Append("            aValidation =  allTrim(GetValueByID('hdQRFitness_OptionValidation_' + i)).split('|');" & vbNewLine)
            sScript.Append("            iValidation = 0; if(aValidation.length > iOption) iValidation = getNumeric(aValidation[iOption]);" & vbNewLine)
            sScript.Append("            if( (iStatus == 1 && iValidation == 1) || (iStatus == 7 && iValidation == 2)) { " & vbNewLine)
            sScript.Append("                sRtn += (IsBlank(sRtn) ? '' : '\n') " & vbNewLine)
            sScript.Append("                    + allTrim(GetValueByID('hdQRFitness_QRFitnessName_' + i)) + ' : ' + allTrim(GetValueByID('cboQRFitness_Option_' + i, 'cbo'));" & vbNewLine)
            sScript.Append("            }   // if Validation fails " & vbNewLine)
            sScript.Append("        }   // if iStatus" & vbNewLine)

            sScript.Append("        str += ((str == '') ? '' : '|~!')" & vbNewLine)
            sScript.Append("            + GetValueByID('hdQRFitness_ID_' + i)" & vbNewLine)
            sScript.Append("            + strFldSep + GetValueByID('hdQRFitness_QRFitnessID_' + i)" & vbNewLine)
            sScript.Append("            + strFldSep + iApplicable + strFldSep + iOption + strFldSep + sRemarks;" & vbNewLine)
            sScript.Append("    }   //for" & vbNewLine)
        End If

        sScript.Append("    SetValueByID('hdQRFitness_SaveData', '', str);" & vbNewLine)
        sScript.Append("    return sRtn;" & vbNewLine)

        sScript.Append("}" & vbNewLine)
        ' -----------------------------------------------------------------

        Return sScript

    End Function

End Class
