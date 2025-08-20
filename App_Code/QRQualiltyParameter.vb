Imports Microsoft.VisualBasic

Public Class QRQualiltyParameter
    Private CommonFxn As CommonLayer.Common
    Public FrontObject As BuyerEaseBH.FrontCommon
    Private POFxn As POClass
    Public dtQRParam As DataTable
    Private DicCapFxn As DictionaryCaption

    Dim strQRID, strQRPOItemHdrID As String
    Dim intMode, intOpenMode As Integer

    Public Sub New(ByVal objCommon As CommonLayer.Common, Optional ByVal objDic As DictionaryCaption = Nothing)
        CommonFxn = objCommon
        DicCapFxn = objDic
        FrontObject = New BuyerEaseBH.FrontCommon(CommonFxn)
        POFxn = New POClass(CommonFxn)
    End Sub

    Public Sub LoadQRParamDetails(ByVal iMode As Integer, ByVal sQRID As String, Optional ByVal sQRPOItemHdrID As String = "", _
                   Optional ByVal iActivityType As Integer = 0, Optional ByVal iOpenMode As Integer = 0, Optional ByVal bCheckPrint As Boolean = False, Optional ByVal ItemID As String = "")

        strQRID = sQRID : strQRPOItemHdrID = sQRPOItemHdrID
        intMode = iMode : intOpenMode = iOpenMode                   ' Open Mode:- 1~Header|0~Footer|6~Item Details 

        If Trim(strQRID) = "" Then Exit Sub
        Dim dsQRParam As DataSet
        Dim strQry, strWhere As String

        ' ------------ Build Where ----------------------------------------
        strWhere = ""
        strWhere &= " AND gm.numVal2 " & IIf(intOpenMode < 5, "<", ">") & " 5  "

        If iActivityType > 0 Then                                               ' iActivityType:- 0~None,1~InLine,2~Mid,3~Final,4~Prilim 
            strWhere &= " AND gm.numVal" & (iActivityType + 2) & " > 0  "
        End If

        If bCheckPrint Then
            strWhere &= " AND gm.numval7 > 0 AND QRParam.IsApplicable > 0 "
        End If

        ' -----------------------------------------------------------------

        ' ------------ Load Saved Values ----------------------------------
        strQry = " SELECT ISNULL(QRParam.pRowID,'') As pRowID, " & _
            "  QRParam.QualityParameterID As QRParamID, ISNULL(gm.MainDescr,'') As Name, " & _
            " ISNULL(gm.Abbrv,'') As Caption, ISNULL(gm.chrVal2,'') As OptionValue, " & _
            " ISNULL(gm.numVal1,0) As PromptType, ISNULL(gm.numVal2,0) As Position, ISNULL(gm.chrVal3,'0') As ImageRequired, " & _
            " " & _
            " ISNULL(QRParam.IsApplicable,0) As IsApplicable, ISNULL(QRParam.OptionSelected,0) As OptionSelected, " & _
            " ISNULL(QRParam.Remarks,'') As Remarks, 0 As recDirty, ISNULL(QRParam.QRPOItemHdrID,'') As QRPOItemHdrID, ISNULL(QRParam.Digitals,'') As Digitals, " & _
            " ISNULL(QRParam.ItemSpecific,0) As ItemSpecific " & _
            "  " & _
            " FROM GenMst gm " & _
            " INNER JOIN QRQualiltyParameterFields QRParam on QRParam.QualityParameterID = gm.pGenRowID " & _
            " " & _
            " WHERE gm.GenId = '555' And QRParam.QRHdrID = '" & Trim(strQRID) & "' " & _
            "    AND ISNULL(QRParam.QRPOItemHdrID,'') = '" & IIf(intOpenMode < 5, "", Trim(strQRPOItemHdrID)) & "'" & _
            "       And ((1=1 " & strWhere & ") Or ISNULL(QRParam.ItemSpecific,0) > 0)"
        ' -----------------------------------------------------------------

        If CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~51~88") > 0 Then ' Item Specific Quality Parameters

            strQry &= "     UNION           "
            ' ------------ Load from Item Master ------------------------------
            strQry &= " SELECT '' As pRowID, " & _
                "  QRParam.QualityParameterID As QRParamID, ISNULL(gm.MainDescr,'') As Name, " & _
                " ISNULL(gm.Abbrv,'') As Caption, ISNULL(gm.chrVal2,'') As OptionValue, " & _
                " ISNULL(gm.numVal1,0) As PromptType, ISNULL(gm.numVal2,0) As Position, '0' As ImageRequired, " & _
                " " & _
                " 0 As IsApplicable, 0 As OptionSelected, " & _
                " '' As Remarks, 0 As recDirty, '' As QRPOItemHdrID, '' As Digitals, 1 As ItemSpecific " & _
                "  " & _
                " FROM GenMst gm " & _
                " INNER JOIN ItemQualiltyParameterFields QRParam on QRParam.QualityParameterID = gm.pGenRowID " & _
                " " & _
                " WHERE ISNULL(QRParam.IsApplicable,0) > 0 And gm.GenId = '555' And QRParam.ItemID = '" & Trim(ItemID) & "' " & _
                "   AND gm.pGenRowID NOT IN ( SELECT QRParam.QualityParameterID FROM QRQualiltyParameterFields QRParam  " & _
                "           WHERE QRParam.QualityParameterID = gm.pGenRowID AND QRParam.QRHdrID = '" & Trim(strQRID) & "' " & _
                "               AND ISNULL(QRParam.QRPOItemHdrID,'') = '" & IIf(intOpenMode < 5, "", Trim(strQRPOItemHdrID)) & "' " & _
                "          " & " ) "
            ' -----------------------------------------------------------------
        End If
        ' ------------ Load Balance Parameters ----------------------------
        If intMode > 0 Then
            strQry &= "     UNION           " & _
                " SELECT '' As pRowID, " & _
                " gm.pGenRowID As QRParamID, ISNULL(gm.MainDescr,'') As Name, " & _
                " ISNULL(gm.Abbrv,'') As Caption, ISNULL(gm.chrVal2,'') As OptionValue, " & _
                " ISNULL(gm.numVal1,0) As PromptType, ISNULL(gm.numVal2,0) As Position, '0' As ImageRequired, " & _
                " 0 As IsApplicable, 0 As OptionSelected, '' As Remarks, 0 As recDirty, '' As QRPOItemHdrID, '' As Digitals, " & _
                " 0 As ItemSpecific " & _
                " FROM GenMst gm " & _
                " WHERE gm.GenId = '555' AND gm.recEnable = 1 " & strWhere & _
                "   AND gm.pGenRowID NOT IN ( SELECT QRParam.QualityParameterID FROM QRQualiltyParameterFields QRParam  " & _
                "           WHERE QRParam.QualityParameterID = gm.pGenRowID AND QRParam.QRHdrID = '" & Trim(strQRID) & "' " & _
                "               AND ISNULL(QRParam.QRPOItemHdrID,'') = '" & IIf(intOpenMode < 5, "", Trim(strQRPOItemHdrID)) & "' " & _
                "          " & strWhere & " ) "
        End If
        ' -----------------------------------------------------------------
        strQry &= " ORDER BY ItemSpecific, Position Desc, " & IIf(Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~51~87")) > 0, "Caption, ", "") & "QRParamID "

        dsQRParam = CommonFxn.GetData(strQry)
        If IsNothing(dsQRParam) OrElse dsQRParam.Tables.Count < 1 Then Exit Sub
        dtQRParam = dsQRParam.Tables(0)
    End Sub
    Public Function DisplayQRFabricStatus() As String
        Dim sHTML, strVal, strAnchor, arrOptionValue() As String
        Dim intLoop, iSr, iPosition, iApplicable As Integer
        Dim blnHasOptions As Boolean

        'If IsNothing(dtQRParam) OrElse dtQRParam.Rows.Count < 1 Then Return ""

        sHTML = "<input type='hidden' id='hdFabricInspection_SaveData' name='hdFabricInspection_SaveData' value = '' /> "
        sHTML &= "<table cellspacing='0' cellpadding='0' width='90%' border='0'>"

        intLoop = 0 : iPosition = -1 : iSr = 0
        'While intLoop < dtQRParam.Rows.Count
        '    If iPosition >= 0 And Val(dtQRParam.Rows(intLoop).Item("Position")) <> iPosition Then
        '        iSr = 0
        '        sHTML &= "<tr><td nowrap colspan='6' class='BorderTop yellow questext2'>&nbsp;"
        '        If IsNothing(DicCapFxn) Then : sHTML &= "more parameters..."
        '        Else : sHTML &= DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~299")
        '        End If
        '        sHTML &= "&nbsp;</td></tr>"
        '    End If
        '    iPosition = Val(dtQRParam.Rows(intLoop).Item("Position"))
        '    iApplicable = Val(dtQRParam.Rows(intLoop).Item("IsApplicable"))
        '    arrOptionValue = Split(Trim(dtQRParam.Rows(intLoop).Item("OptionValue")), ")S(")
        '    If arrOptionValue.Length < 2 Then ReDim Preserve arrOptionValue(1)
        '    blnHasOptions = Trim(dtQRParam.Rows(intLoop).Item("Caption")) <> "" And Trim(arrOptionValue(0)) <> ""
        '    strAnchor = "" : If intMode > 0 Then strAnchor = "<a class='questions' href='javascript:jsCallMasterForm(" & Chr(34) & "GEN_ENTRY" & Chr(34) & "," & Chr(34) & "555" & Chr(34) & "," & Chr(34) & "25" & Chr(34) & "," & Chr(34) & "301082000" & Chr(34) & "," & Chr(34) & dtQRParam.Rows(intLoop).Item("QRParamID") & Chr(34) & ");'>"

        '    sHTML &= "<tr>" : iSr += 1
        '    sHTML &= "<td nowrap width='1%' align='right' valign='middle' class='BorderRight BorderBottom'>&nbsp;" & iSr & ".&nbsp;</td>"
        '    sHTML &= "<td nowrap width='1%' align='left' valign='middle' class='BorderRight BorderBottom'>&nbsp;"
        '    sHTML &= "" & strAnchor & " " & Trim(dtQRParam.Rows(intLoop).Item("Name")) & "</a>&nbsp;"
        '    sHTML &= "<input type='hidden' id='hdQRParam_ID_" & intLoop & "' name='hdQRParam_ID_" & intLoop & "' value = '" & Trim(dtQRParam.Rows(intLoop).Item("pRowID")) & "' /> "
        '    sHTML &= "<input type='hidden' id='hdQRParam_QRParamID_" & intLoop & "' name='hdQRParam_QRParamID_" & intLoop & "' value = '" & Trim(dtQRParam.Rows(intLoop).Item("QRParamID")) & "' /> "
        '    sHTML &= "<input type='hidden' id='hdQRParam_QRParamName_" & intLoop & "' name='hdQRParam_QRParamName_" & intLoop & "' value = '" & FrontObject.FixJSText(Trim(dtQRParam.Rows(intLoop).Item("Name"))) & "' /> "
        '    sHTML &= "</td>"

        '    '' Applicability
        '    sHTML &= "<td nowrap width='1%' align='left' valign='middle' class='BorderRight BorderBottom'>"
        '    If Val(dtQRParam.Rows(intLoop).Item("PromptType")) < 1 Then
        '        sHTML &= "<input type='checkbox' id='chkQRParam_IsApplicable_" & intLoop & "' name='chkQRParam_IsApplicable_" & intLoop & "' value='1' " _
        '            & " " & IIf(iApplicable > 0, "checked", "") & " " & IIf(intMode > 0, "", " disabled ") & " " _
        '            & " onclick='javascript:QRParam_OnApplicableChecked(" & intLoop & ", false)' />"
        '        sHTML &= "<a class='questext' " & IIf(intMode > 0, "", " disabled ") & " " _
        '            & " href='javascript:QRParam_OnApplicableChecked(" & intLoop & ", true)' >Applicable</a>"
        '        sHTML &= "<input type='hidden' id='hdQRParam_IsApplicable_" & intLoop & "' name='hdQRParam_IsApplicable_" & intLoop & "' value = '" & iApplicable & "' /> "
        '    Else
        '        sHTML &= FrontObject.BuildHTMLRadioList("Yes~1|No~0", "QRParam_IsApplicable_" & intLoop, iApplicable, intMode > 0, "", _
        '            "javascript:QRParam_OnApplicableRadio(" & intLoop & ",##VALUE##)", True)
        '    End If
        '    sHTML &= "</td>"

        '    '' Caption
        '    sHTML &= "<td nowrap width='1%' nowrap align='right' valign='middle' class='BorderRight BorderBottom questext2'>&nbsp;&nbsp;&nbsp;"
        '    If blnHasOptions Then
        '        sHTML &= "<span class ='questext2' id='spnQRParam_Caption_" & intLoop & "' name='spnQRParam_Caption_" & intLoop & "' " _
        '                & " style='" & IIf(iApplicable > 0, "", "display:none;") & "' >" _
        '            & "" & Trim(dtQRParam.Rows(intLoop).Item("Caption")) & ":&nbsp;</span>"
        '    End If
        '    sHTML &= "&nbsp;</td>"

        '    '' Combo
        '    sHTML &= "<td width='20%' nowrap align='left' valign='middle' class='BorderRight BorderBottom questext2'>"
        '    If blnHasOptions Then
        '        strVal = "javascript:SetComboBoxByID(" & Chr(34) & "cboQRParam_Option_" & intLoop & "" & Chr(34) & "," & Chr(34) & "hdQRParam_Option_" & intLoop & "" & Chr(34) & ")"
        '        sHTML &= FrontObject.BuildHTMLCombo(Trim(arrOptionValue(0)), "cboQRParam_Option_" & intLoop, _
        '            Trim(Val(dtQRParam.Rows(intLoop).Item("OptionSelected"))), strVal, 0, intMode > 0, "95%", _
        '            IIf(iApplicable > 0, "", "display:none;"))
        '        sHTML &= "<input type='hidden' id='hdQRParam_Option_" & intLoop & "' name='hdQRParam_Option_" & intLoop & "' value='" & Val(dtQRParam.Rows(intLoop).Item("OptionSelected")) & "' /> "
        '        sHTML &= "<input type='hidden' id='hdQRParam_OptionValidation_" & intLoop & "' name='hdQRParam_OptionValidation_" & intLoop & "' value='" & Trim(arrOptionValue(1)) & "' /> "
        '    Else : sHTML &= "&nbsp;"
        '    End If
        '    sHTML &= "</td>"

        '    '' Remarks
        '    sHTML &= "<td width = '80%' nowrap align='left' valign='middle' class='BorderBottom'>&nbsp;"
        '    ' If blnHasOptions Then
        '    sHTML &= "<input type='text' id='txtQRParam_Remarks_" & intLoop & "' name='txtQRParam_Remarks_" & intLoop & "' " _
        '        & " " & IIf(intMode > 0, "", "readonly") & " " _
        '        & " value = '" & FrontObject.FixJSText(Trim(dtQRParam.Rows(intLoop).Item("Remarks"))) & "' " _
        '        & " class='InputBorder questext2' style='width:96%;' />"  '  " & IIf(iApplicable > 0, "", "display:none;") & "
        '    'Else : sHTML &= "&nbsp;"
        '    'End If
        '    sHTML &= "</td>"
        '    sHTML &= "</tr>"

        '    intLoop += 1
        'End While
        sHTML &= "<tr style='color: black; background-color: rgb(255, 255, 224);height:22px;'>"
        sHTML &= "<td nowrap width='100%' style='height:22px' align='center' valign='middle'  colspan='5' class='silver BorderRightWhite BorderTopSilver questext2 Bold'>&nbsp;" & "AUDIT" & "&nbsp;</td>"
       
        sHTML &= "</tr>"

        sHTML &= "<tr>"
        sHTML &= "<td nowrap width='20%' style='height:22px' align='center' valign='middle' class='silver BorderRightWhite BorderTopSilver questext2 Bold'>&nbsp;" & "AUDIT" & "&nbsp;</td>"
        sHTML &= "<td nowrap width='20%' style='height:22px' align='center' valign='middle' class='silver BorderRightWhite BorderTopSilver questext2 Bold'>&nbsp;" & "SHELL" & "&nbsp;</td>"
        sHTML &= "<td nowrap width='20%' style='height:22px' align='center' valign='middle' class='silver BorderRightWhite BorderTopSilver questext2 Bold'>&nbsp;" & "LINING" & "&nbsp;</td>"
        sHTML &= "<td nowrap width='20%' style='height:22px' align='center' valign='middle' class='silver BorderRightWhite BorderTopSilver questext2 Bold'>&nbsp;" & "OTHER" & "&nbsp;</td>"
        sHTML &= "<td nowrap width='20%' style='height:22px' align='center' valign='middle' class='silver BorderRightWhite BorderTopSilver questext2 Bold'>&nbsp;" & "REMARKS" & "&nbsp;</td>"
        sHTML &= "</tr>"

        sHTML &= "<tr>"
        sHTML &= "<td nowrap width='20%' style='height:22px' align='left' valign='middle' class='BorderLeft BorderRight BorderBottom questext2'>&nbsp;" & "Content" & "&nbsp;</td>"
        sHTML &= "<td nowrap width='20%' style='height:22px' align='left' valign='middle' class='BorderRight BorderBottom questext2'>&nbsp;" & "<input type='text' id='txtContent_Shell' name='txtContent_Shell' class='InputNoBorder questext2' style='width:95%'/><input type='hidden' id='txtHidden_1' name='txtHidden_1' class='InputNoBorder questext2' value='' style='width:95%'/>" & "</td>"
        sHTML &= "<td nowrap width='20%' style='height:22px' align='left' valign='middle' class='BorderRight BorderBottom questext2'>&nbsp;" & "<input type='text' id='txtContent_Lining' name='txtContent_Lining' class='InputNoBorder questext2' style='width:95%'/>" & "</td>"
        sHTML &= "<td nowrap width='20%'  style='height:22px'align='left' valign='middle' class='BorderRight BorderBottom questext2'>&nbsp;" & "<input type='text' id='txtContent_Other' name='txtContent_Other' class='InputNoBorder questext2' style='width:95%'/>" & "</td>"
        sHTML &= "<td nowrap width='20%' align='left' valign='middle' class='BorderRight BorderBottom questext2'>&nbsp;" & "<input type='text' id='txtContent_Remarks' name='txtContent_Remarks' class='InputNoBorder questext2' style='width:95%'/>" & "&nbsp;</td>"
        sHTML &= "</tr>"

        sHTML &= "<tr>"
        sHTML &= "<td nowrap width='20%' style='height:22px' align='left' valign='middle' class='BorderLeft BorderRight BorderBottom questext2'>&nbsp;" & "Count Construction" & "&nbsp;</td>"
        sHTML &= "<td nowrap width='20%' style='height:22px' align='left' valign='middle' class='BorderRight BorderBottom questext2'>&nbsp;" & "<input type='text' id='txtCountConstruction_Shell' name='txtCountConstruction_Shell' class='InputNoBorder questext2' style='width:95%'/><input type='hidden' id='txtHidden_2' name='txtHidden_2' class='InputNoBorder questext2' value='' style='width:95%'/>" & "</td>"
        sHTML &= "<td nowrap width='20%' style='height:22px' align='left' valign='middle' class='BorderRight BorderBottom questext2'>&nbsp;" & "<input type='text' id='txtCountConstruction_Lining' name='txtCountConstruction_Lining' class='InputNoBorder questext2' style='width:95%'/>" & "</td>"
        sHTML &= "<td nowrap width='20%'  style='height:22px'align='left' valign='middle' class='BorderRight BorderBottom questext2'>&nbsp;" & "<input type='text' id='txtCountConstruction_Other' name='txtCountConstruction_Other' class='InputNoBorder questext2' style='width:95%'/>" & "</td>"
        sHTML &= "<td nowrap width='20%' align='left' valign='middle' class='BorderRight BorderBottom questext2'>&nbsp;" & "<input type='text' id='txtCountConstruction_Remarks' name='txtCountConstruction_Remarks' class='InputNoBorder questext2' style='width:95%'/>" & "&nbsp;</td>"
        sHTML &= "</tr>"

         sHTML &= "<tr>"
        sHTML &= "<td nowrap width='20%' style='height:22px' align='left' valign='middle' class='BorderLeft BorderRight BorderBottom questext2'>&nbsp;" & "GSM" & "&nbsp;</td>"
        sHTML &= "<td nowrap width='20%' style='height:22px' align='left' valign='middle' class='BorderRight BorderBottom questext2'>&nbsp;" & "<input type='text' id='txtGSM_Shell' name='txtGSM_Shell' class='InputNoBorder questext2' style='width:95%'/><input type='hidden' id='txtHidden_3' name='txtHidden_3' class='InputNoBorder questext2' value='' style='width:95%'/>" & "</td>"
        sHTML &= "<td nowrap width='20%' style='height:22px' align='left' valign='middle' class='BorderRight BorderBottom questext2'>&nbsp;" & "<input type='text' id='txtGSM_Lining' name='txtGSM_Lining' class='InputNoBorder questext2' style='width:95%'/>" & "</td>"
        sHTML &= "<td nowrap width='20%'  style='height:22px'align='left' valign='middle' class='BorderRight BorderBottom questext2'>&nbsp;" & "<input type='text' id='txtGSM_Other' name='txtGSM_Other' class='InputNoBorder questext2' style='width:95%'/>" & "</td>"
        sHTML &= "<td nowrap width='20%' align='left' valign='middle' class='BorderRight BorderBottom questext2'>&nbsp;" & "<input type='text' id='txtCountGSM_Remarks' name='txtGSM_Remarks' class='InputNoBorder questext2' style='width:95%'/>" & "&nbsp;</td>"
        sHTML &= "</tr>"

        sHTML &= "<tr>"
        sHTML &= "<td nowrap width='20%' style='height:22px' align='left' valign='middle' class='BorderLeft BorderRight BorderBottom questext2'>&nbsp;" & "Fabric Width" & "&nbsp;</td>"
        sHTML &= "<td nowrap width='20%' style='height:22px' align='left' valign='middle' class='BorderRight BorderBottom questext2'>&nbsp;" & "<input type='text' id='txtFabricWidth_Shell' name='txtFabricWidth_Shell' class='InputNoBorder questext2' style='width:95%'/><input type='hidden' id='txtHidden_4' name='txtHidden_4' class='InputNoBorder questext2' value='' style='width:95%'/>" & "</td>"
        sHTML &= "<td nowrap width='20%' style='height:22px' align='left' valign='middle' class='BorderRight BorderBottom questext2'>&nbsp;" & "<input type='text' id='txtFabricWidth_Lining' name='txtFabricWidth_Lining' class='InputNoBorder questext2' style='width:95%'/>" & "</td>"
        sHTML &= "<td nowrap width='20%'  style='height:22px'align='left' valign='middle' class='BorderRight BorderBottom questext2'>&nbsp;" & "<input type='text' id='txtFabricWidth_Other' name='txtFabricWidth_Other' class='InputNoBorder questext2' style='width:95%'/>" & "</td>"
        sHTML &= "<td nowrap width='20%' align='left' valign='middle' class='BorderRight BorderBottom questext2'>&nbsp;" & "<input type='text' id='txtCountFabricWidth_Remarks' name='txtFabricWidth_Remarks' class='InputNoBorder questext2' style='width:95%'/>" & "&nbsp;</td>"
        sHTML &= "</tr>"
        sHTML &= "<tr>"
        sHTML &= "<td nowrap width='20%' style='height:22px' align='left' valign='middle' class='BorderLeft BorderRight BorderBottom questext2'>&nbsp;" & "No. Of Lots" & "&nbsp;</td>"
        sHTML &= "<td nowrap width='20%' style='height:22px' align='left' valign='middle' class='BorderRight BorderBottom questext2'>&nbsp;" & "<input type='text' id='txtNoOfLots_Shell' name='txtNoOfLots_Shell' class='InputNoBorder questext2' style='width:95%'/><input type='hidden' id='txtHidden_6' name='txtHidden_6' class='InputNoBorder questext2' value='' style='width:95%'/>" & "</td>"
        sHTML &= "<td nowrap width='20%' style='height:22px' align='left' valign='middle' class='BorderRight BorderBottom questext2'>&nbsp;" & "<input type='text' id='txtNoOfLots_Lining' name='txtNoOfLots_Lining' class='InputNoBorder questext2' style='width:95%'/>" & "</td>"
        sHTML &= "<td nowrap width='20%'  style='height:22px'align='left' valign='middle' class='BorderRight BorderBottom questext2'>&nbsp;" & "<input type='text' id='txtNoOfLots_Other' name='txtNoOfLots_Other' class='InputNoBorder questext2' style='width:95%'/>" & "</td>"
        sHTML &= "<td nowrap width='20%' align='left' valign='middle' class='BorderRight BorderBottom questext2'>&nbsp;" & "<input type='text' id='txtNoOfLots_Remarks' name='txtNoOfLots_Remarks' class='InputNoBorder questext2' style='width:95%'/>" & "&nbsp;</td>"
        sHTML &= "</tr>"

        sHTML &= "<tr>"
        sHTML &= "<td nowrap width='20%' style='height:22px' align='left' valign='middle' class='BorderLeft BorderRight BorderBottom questext2'>&nbsp;" & "Required Quantity" & "&nbsp;</td>"
        sHTML &= "<td nowrap width='20%' style='height:22px' align='left' valign='middle' class='BorderRight BorderBottom questext2'>&nbsp;" & "<input type='text' id='txtRequiredQuantity_Shell' name='txtRequiredQuantity_Shell' class='InputNoBorder questext2' style='width:95%'/><input type='hidden' id='txtHidden_7' name='txtHidden_7' class='InputNoBorder questext2' value='' style='width:95%'/>" & "</td>"
        sHTML &= "<td nowrap width='20%' style='height:22px' align='left' valign='middle' class='BorderRight BorderBottom questext2'>&nbsp;" & "<input type='text' id='txtRequiredQuantity_Lining' name='txtRequiredQuantity_Lining' class='InputNoBorder questext2' style='width:95%'/>" & "</td>"
        sHTML &= "<td nowrap width='20%'  style='height:22px'align='left' valign='middle' class='BorderRight BorderBottom questext2'>&nbsp;" & "<input type='text' id='txtRequiredQuantity_Other' name='txtRequiredQuantity_Other' class='InputNoBorder questext2' style='width:95%'/>" & "</td>"
        sHTML &= "<td nowrap width='20%' align='left' valign='middle' class='BorderRight BorderBottom questext2'>&nbsp;" & "<input type='text' id='txtRequiredQuantity_Remarks' name='txtRequiredQuantity_Remarks' class='InputNoBorder questext2' style='width:95%'/>" & "&nbsp;</td>"
        sHTML &= "</tr>"

        sHTML &= "<tr>"
        sHTML &= "<td nowrap width='20%' style='height:22px' align='left' valign='middle' class='BorderLeft BorderRight BorderBottom questext2'>&nbsp;" & "InHouse Quantity" & "&nbsp;</td>"
        sHTML &= "<td nowrap width='20%' style='height:22px' align='left' valign='middle' class='BorderRight BorderBottom questext2'>&nbsp;" & "<input type='text' id='txtInHouseQuantity_Shell' name='txtInHouseQuantity_Shell' class='InputNoBorder questext2' style='width:95%'/><input type='hidden' id='txtHidden_8' name='txtHidden_8' class='InputNoBorder questext2' value='' style='width:95%'/>" & "</td>"
        sHTML &= "<td nowrap width='20%' style='height:22px' align='left' valign='middle' class='BorderRight BorderBottom questext2'>&nbsp;" & "<input type='text' id='txtInHouseQuantity_Lining' name='txtInHouseQuantity_Lining' class='InputNoBorder questext2' style='width:95%'/>" & "</td>"
        sHTML &= "<td nowrap width='20%'  style='height:22px'align='left' valign='middle' class='BorderRight BorderBottom questext2'>&nbsp;" & "<input type='text' id='txtInHouseQuantity_Other' name='txtInHouseQuantity_Other' class='InputNoBorder questext2' style='width:95%'/>" & "</td>"
        sHTML &= "<td nowrap width='20%' align='left' valign='middle' class='BorderRight BorderBottom questext2'>&nbsp;" & "<input type='text' id='txtInHouseQuantity_Remarks' name='txtInHouseQuantity_Remarks' class='InputNoBorder questext2' style='width:95%'/>" & "&nbsp;</td>"
        sHTML &= "</tr>"

        sHTML &= "<tr>"
        sHTML &= "<td nowrap width='20%' style='height:22px' align='left' valign='middle' class='BorderLeft BorderRight BorderBottom questext2'>&nbsp;" & "Color / Print" & "&nbsp;</td>"
        sHTML &= "<td nowrap width='20%' style='height:22px' align='left' valign='middle' class='BorderRight BorderBottom questext2'>&nbsp;" & "<input type='text' id='txtColor_Print_Shell' name='txtColor_Print_Shell' class='InputNoBorder questext2' style='width:95%'/><input type='hidden' id='txtHidden_9' name='txtHidden_9' class='InputNoBorder questext2' value='' style='width:95%'/>" & "</td>"
        sHTML &= "<td nowrap width='20%' style='height:22px' align='left' valign='middle' class='BorderRight BorderBottom questext2'>&nbsp;" & "<input type='text' id='txtColor_Print_Lining' name='txtColor_Print_Lining' class='InputNoBorder questext2' style='width:95%'/>" & "</td>"
        sHTML &= "<td nowrap width='20%'  style='height:22px'align='left' valign='middle' class='BorderRight BorderBottom questext2'>&nbsp;" & "<input type='text' id='txtColor_Print_Other' name='txtColor_Print_Other' class='InputNoBorder questext2' style='width:95%'/>" & "</td>"
        sHTML &= "<td nowrap width='20%' align='left' valign='middle' class='BorderRight BorderBottom questext2'>&nbsp;" & "<input type='text' id='txtColor_Print_Remarks' name='txtColor_Print_Remarks' class='InputNoBorder questext2' style='width:95%'/>" & "&nbsp;</td>"
        sHTML &= "</tr>"

        sHTML &= "<tr>"
        sHTML &= "<td nowrap width='20%' style='height:22px' align='left' valign='middle' class='BorderLeft BorderRight BorderBottom questext2'>&nbsp;" & "GPT Report" & "&nbsp;</td>"
        sHTML &= "<td nowrap width='20%' style='height:22px' align='left' valign='middle' class='BorderRight BorderBottom questext2'>&nbsp;" & "<select id='drpGptReport_Shell' name='drpGptReport_Shell' class='InputNoBorder questext2' style='width:95%'></select><input type='hidden' id='txtHidden_10' name='txtHidden_10' class='InputNoBorder questext2' value='' style='width:95%'/>" & "</td>"
        sHTML &= "<td nowrap width='20%' style='height:22px' align='left' valign='middle' class='BorderRight BorderBottom questext2'>&nbsp;" & "<select id='drpGptReport_Lining' name='drpGptReport_Lining' class='InputNoBorder questext2' style='width:95%'></select>" & "</td>"
        sHTML &= "<td nowrap width='20%'  style='height:22px'align='left' valign='middle' class='BorderRight BorderBottom questext2'>&nbsp;" & "<select id='drpGptReport_Other' name='drpGptReport_Other' class='InputNoBorder questext2' style='width:95%'></select>" & "</td>"
        sHTML &= "<td nowrap width='20%' align='left' valign='middle' class='BorderRight BorderBottom questext2'>&nbsp;" & "<input type='text' id='txtGptReport_Remarks' name='txtGptReport_Remarks' class='InputNoBorder questext2' style='width:95%'/>" & "&nbsp;</td>"
        sHTML &= "</tr>"

        sHTML &= "<tr>"
        sHTML &= "<td nowrap width='20%' style='height:22px' align='left' valign='middle' class='BorderLeft BorderRight BorderBottom questext2'>&nbsp;" & "FPT Report" & "&nbsp;</td>"
        sHTML &= "<td nowrap width='20%' style='height:22px' align='left' valign='middle' class='BorderRight BorderBottom questext2'>&nbsp;" & "<select id='drpFptReport_Shell' name='drpFptReport_Shell' class='InputNoBorder questext2' style='width:95%'></select><input type='hidden' id='txtHidden_11' name='txtHidden_11' class='InputNoBorder questext2' value='' style='width:95%'/>" & "</td>"
        sHTML &= "<td nowrap width='20%' style='height:22px' align='left' valign='middle' class='BorderRight BorderBottom questext2'>&nbsp;" & "<select id='drpFptReport_Lining' name='drpFptReport_Lining' class='InputNoBorder questext2' style='width:95%'></select>" & "</td>"
        sHTML &= "<td nowrap width='20%'  style='height:22px'align='left' valign='middle' class='BorderRight BorderBottom questext2'>&nbsp;" & "<select id='drpFptReport_Other' name='drpFptReport_Other' class='InputNoBorder questext2' style='width:95%'></select>" & "</td>"
        sHTML &= "<td nowrap width='20%' align='left' valign='middle' class='BorderRight BorderBottom questext2'>&nbsp;" & "<input type='text' id='txtFptReport_Remarks' name='txtFptReport_Remarks' class='InputNoBorder questext2' style='width:95%'/>" & "&nbsp;</td>"
        sHTML &= "</tr>"

        sHTML &= "</table>"
       
        Return sHTML
    End Function
    Public Function DisplayQRFabricStatus1() As String
        Dim sHTML, strVal, strAnchor, arrOptionValue() As String
        Dim intLoop, iSr, iPosition, iApplicable As Integer
        Dim blnHasOptions As Boolean

        If IsNothing(dtQRParam) OrElse dtQRParam.Rows.Count < 1 Then Return ""

        sHTML = "<input type='hidden' id='hdFabricInspection1_SaveData' name='hdFabricInspection1_SaveData' value = '' /> "
        'sHTML &= "<table cellspacing='0' cellpadding='0' width='100%' border='0'>"
        sHTML &= "<table id='InspectionReportEntry1_FabricInspection_Table' name='InspectionReportEntry1_FabricInspection_Table' width='60%' cellspacing='0' cellpadding='2' border='0' borderColor='silver' runat='server'>"

        sHTML &= "<tr style='color: black; background-color: rgb(255, 255, 224);height:22px;'>"
        sHTML &= "<td nowrap width='100%'  align='center' valign='middle' backcolor='yellow' colspan='5' class='BorderLeft BorderRight BorderBottom questext2'>&nbsp;" & "DEFECTS" & "&nbsp;</td>"
        
        sHTML &= "<tr>"
        sHTML &= "<td nowrap width='20%' style='height:22px' align='center' valign='middle' class='BorderLeft BorderRight BorderBottom questext2'>&nbsp;" & "" & "&nbsp;</td>"
        sHTML &= "<td nowrap width='20%' style='height:22px' align='center' valign='middle' class='BorderRight BorderBottom questext2'>&nbsp;" & "SHELL" & "&nbsp;</td>"
        sHTML &= "<td nowrap width='20%' style='height:22px' align='center' valign='middle' class='BorderRight BorderBottom questext2'>&nbsp;" & "LINING" & "&nbsp;</td>"
        sHTML &= "<td nowrap width='20%' style='height:22px' align='center' valign='middle' class='BorderRight BorderBottom questext2' >&nbsp;" & "OTHER" & "&nbsp;</td>"
        sHTML &= "<td nowrap width='20%' style='height:22px' align='center' valign='middle' class='BorderRight BorderBottom questext2'>&nbsp;" & "REMARKS" & "&nbsp;</td>"
        sHTML &= "</tr>"

        sHTML &= "<tr>"
        sHTML &= "<td nowrap width='20%' style='height:22px' align='left' valign='middle' class='BorderLeft BorderRight BorderBottom questext2'>&nbsp;" & "Shrinkage" & "&nbsp;</td>"
        sHTML &= "<td nowrap width='20%' style='height:22px' align='left' valign='middle' class='BorderRight BorderBottom questext2'>&nbsp;" & "<select id='drpShrinkage_Shell' name='drpShrinkage_Shell' class='InputNoBorder questext2' style='width:95%'></select><input type='hidden' id='txtHidden_12' name='txtHidden_12' class='InputNoBorder questext2' value='' style='width:95%'/>" & "</td>"
        sHTML &= "<td nowrap width='20%' style='height:22px' align='left' valign='middle' class='BorderRight BorderBottom questext2'>&nbsp;" & "<select id='drpShrinkage_Lining' name='drpShrinkage_Lining' class='InputNoBorder questext2' style='width:95%'></select>" & "</td>"
        sHTML &= "<td nowrap width='20%'  style='height:22px'align='left' valign='middle' class='BorderRight BorderBottom questext2'>&nbsp;" & "<select id='drpShrinkage_Other' name='drpShrinkage_Other' class='InputNoBorder questext2' style='width:95%'></select>" & "</td>"
        sHTML &= "<td nowrap width='20%' align='left' valign='middle' class='BorderRight BorderBottom questext2'>&nbsp;" & "<input type='text' id='txtShrinkage_Remarks' name='txtShrinkage_Remarks' class='InputNoBorder questext2' style='width:95%'/>" & "&nbsp;</td>"
        sHTML &= "</tr>"

        sHTML &= "<tr>"
        sHTML &= "<td nowrap width='20%' style='height:22px' align='left' valign='middle' class='BorderLeft BorderRight BorderBottom questext2'>&nbsp;" & "Bowing" & "&nbsp;</td>"
        sHTML &= "<td nowrap width='20%' style='height:22px' align='left' valign='middle' class='BorderRight BorderBottom questext2'>&nbsp;" & "<select id='drpBowing_Shell' name='drpBowing_Shell' class='InputNoBorder questext2' style='width:95%'></select><input type='hidden' id='txtHidden_13' name='txtHidden_13' class='InputNoBorder questext2 ' value='' style='width:95%'/>" & "</td>"
        sHTML &= "<td nowrap width='20%' style='height:22px' align='left' valign='middle' class='BorderRight BorderBottom questext2'>&nbsp;" & "<select id='drpBowing_Lining' name='drpBowing_Lining' class='InputNoBorder questext2 ' style='width:95%'></select>" & "</td>"
        sHTML &= "<td nowrap width='20%'  style='height:22px'align='left' valign='middle' class='BorderRight BorderBottom questext2'>&nbsp;" & "<select id='drpBowing_Other' name='drpBowing_Other' class='InputNoBorder questext2 ' style='width:95%'></select>" & "</td>"
        sHTML &= "<td nowrap width='20%' align='left' valign='middle' class='BorderRight BorderBottom questext2'>&nbsp;" & "<input type='text' id='txtBowing_Remarks' name='txtBowing_Remarks' class='InputNoBorder questext2 ' style='width:95%'/>" & "&nbsp;</td>"
        sHTML &= "</tr>"

        sHTML &= "<tr>"
        sHTML &= "<td nowrap width='20%' style='height:22px' align='left' valign='middle' class='BorderLeft BorderRight BorderBottom questext2'>&nbsp;" & "Center Salwage" & "&nbsp;</td>"
        sHTML &= "<td nowrap width='20%' style='height:22px' align='left' valign='middle' class='BorderRight BorderBottom questext2'>&nbsp;" & "<select id='drpCenterSalwage_Shell' name='drpCenterSalwage_Shell' class='InputNoBorder questext2 ' style='width:95%'></select><input type='hidden' id='txtHidden_14' name='txtHidden_14' class='InputNoBorder questext2 ' value='' style='width:95%'/>" & "</td>"
        sHTML &= "<td nowrap width='20%' style='height:22px' align='left' valign='middle' class='BorderRight BorderBottom questext2'>&nbsp;" & "<select id='drpCenterSalwage_Lining' name='drpCenterSalwage_Lining' class='InputNoBorder questext2 ' style='width:95%'></select>" & "</td>"
        sHTML &= "<td nowrap width='20%'  style='height:22px'align='left' valign='middle' class='BorderRight BorderBottom questext2'>&nbsp;" & "<select id='drpCenterSalwage_Other' name='drpCenterSalwage_Other' class='InputNoBorder questext2 ' style='width:95%'></select>" & "</td>"
        sHTML &= "<td nowrap width='20%' align='left' valign='middle' class='BorderRight BorderBottom questext2'>&nbsp;" & "<input type='text' id='txtCenterSalwage_Remarks' name='txtCenterSalwage_Remarks' class='InputNoBorder questext2 ' style='width:95%'/>" & "&nbsp;</td>"
        sHTML &= "</tr>"

        sHTML &= "<tr>"
        sHTML &= "<td nowrap width='20%' style='height:22px' align='left' valign='middle' class='BorderLeft BorderRight BorderBottom questext2'>&nbsp;" & "Fabric Howls" & "&nbsp;</td>"
        sHTML &= "<td nowrap width='20%' style='height:22px' align='left' valign='middle' class='BorderRight BorderBottom questext2'>&nbsp;" & "<select id='drpFabricHowls_Shell' name='drpFabricHowls_Shell' class='InputNoBorder questext2 ' style='width:95%'></select><input type='hidden' id='txtHidden_15' name='txtHidden_15' class='InputNoBorder questext2 ' value='' style='width:95%'/>" & "</td>"
        sHTML &= "<td nowrap width='20%' style='height:22px' align='left' valign='middle' class='BorderRight BorderBottom questext2'>&nbsp;" & "<select id='drpFabricHowls_Lining' name='drpFabricHowls_Lining' class='InputNoBorder questext2 ' style='width:95%'></select>" & "</td>"
        sHTML &= "<td nowrap width='20%'  style='height:22px'align='left' valign='middle' class='BorderRight BorderBottom questext2'>&nbsp;" & "<select id='drpFabricHowls_Other' name='drpFabricHowls_Other' class='InputNoBorder questext2 ' style='width:95%'></select>" & "</td>"
        sHTML &= "<td nowrap width='20%' align='left' valign='middle' class='BorderRight BorderBottom questext2'>&nbsp;" & "<input type='text' id='txtFabricHowls_Remarks' name='txtFabricHowls_Remarks' class='InputNoBorder questext2 ' style='width:95%'/>" & "&nbsp;</td>"
        sHTML &= "</tr>"

        sHTML &= "<tr>"
        sHTML &= "<td nowrap width='20%' style='height:22px' align='left' valign='middle' class='BorderLeft BorderRight BorderBottom questext2'>&nbsp;" & "Slubs" & "&nbsp;</td>"
        sHTML &= "<td nowrap width='20%' style='height:22px' align='left' valign='middle' class='BorderRight BorderBottom questext2'>&nbsp;" & "<select id='drpSlubs_Shell' name='drpSlubs_Shell' class='InputNoBorder questext2 ' style='width:95%'></select><input type='hidden' id='txtHidden_16' name='txtHidden_16' class='InputNoBorder questext2 ' value='' style='width:95%'/>" & "</td>"
        sHTML &= "<td nowrap width='20%' style='height:22px' align='left' valign='middle' class='BorderRight BorderBottom questext2'>&nbsp;" & "<select id='drpSlubs_Lining' name='drpSlubs_Lining' class='InputNoBorder questext2 ' style='width:95%'></select>" & "</td>"
        sHTML &= "<td nowrap width='20%'  style='height:22px'align='left' valign='middle' class='BorderRight BorderBottom questext2'>&nbsp;" & "<select id='drpSlubs_Other' name='drpSlubs_Other' class='InputNoBorder questext2 ' style='width:95%'></select>" & "</td>"
        sHTML &= "<td nowrap width='20%' align='left' valign='middle' class='BorderRight BorderBottom questext2'>&nbsp;" & "<input type='text' id='txtSlubs_Remarks' name='txtSlubs_Remarks' class='InputNoBorder questext2 ' style='width:95%'/>" & "&nbsp;</td>"
        sHTML &= "</tr>"

        sHTML &= "<tr>"
        sHTML &= "<td nowrap width='20%' style='height:22px' align='left' valign='middle' class='BorderLeft BorderRight BorderBottom questext2'>&nbsp;" & "Shade Variation" & "&nbsp;</td>"
        sHTML &= "<td nowrap width='20%' style='height:22px' align='left' valign='middle' class='BorderRight BorderBottom questext2'>&nbsp;" & "<select id='drpShadeVariation_Shell' name='drpShadeVariation_Shell' class='InputNoBorder questext2 ' style='width:95%'></select><input type='hidden' id='txtHidden_17' name='txtHidden_17' class='InputNoBorder questext2 ' value='' style='width:95%'/>" & "</td>"
        sHTML &= "<td nowrap width='20%' style='height:22px' align='left' valign='middle' class='BorderRight BorderBottom questext2'>&nbsp;" & "<select id='drpShadeVariation_Lining' name='drpShadeVariation_Lining' class='InputNoBorder questext2 ' style='width:95%'></select>" & "</td>"
        sHTML &= "<td nowrap width='20%'  style='height:22px'align='left' valign='middle' class='BorderRight BorderBottom questext2'>&nbsp;" & "<select id='drpShadeVariation_Other' name='drpShadeVariation_Other' class='InputNoBorder questext2 ' style='width:95%'></select>" & "</td>"
        sHTML &= "<td nowrap width='20%' align='left' valign='middle' class='BorderRight BorderBottom questext2'>&nbsp;" & "<input type='text' id='txtShadeVariation_Remarks' name='txtShadeVariation_Remarks' class='InputNoBorder questext2 ' style='width:95%'/>" & "&nbsp;</td>"
        sHTML &= "</tr>"

        sHTML &= "<tr>"
        sHTML &= "<td nowrap width='20%' style='height:22px' align='left' valign='middle' class='BorderLeft BorderRight BorderBottom questext2'>&nbsp;" & "Color Fastness" & "&nbsp;</td>"
        sHTML &= "<td nowrap width='20%' style='height:22px' align='left' valign='middle' class='BorderRight BorderBottom questext2'>&nbsp;" & "<select id='drpColorFastness_Shell' name='drpColorFastness_Shell' class='InputNoBorder questext2 ' style='width:95%'></select><input type='hidden' id='txtHidden_18' name='txtHidden_18' class='InputNoBorder questext2 ' value='' style='width:95%'/>" & "</td>"
        sHTML &= "<td nowrap width='20%' style='height:22px' align='left' valign='middle' class='BorderRight BorderBottom questext2'>&nbsp;" & "<select id='drpColorFastness_Lining' name='drpColorFastness_Lining' class='InputNoBorder questext2 ' style='width:95%'></select>" & "</td>"
        sHTML &= "<td nowrap width='20%'  style='height:22px'align='left' valign='middle' class='BorderRight BorderBottom questext2'>&nbsp;" & "<select id='drpColorFastness_Other' name='drpColorFastness_Other' class='InputNoBorder questext2 ' style='width:95%'></select>" & "</td>"
        sHTML &= "<td nowrap width='20%' align='left' valign='middle' class='BorderRight BorderBottom questext2'>&nbsp;" & "<input type='text' id='txtColorFastness_Remarks' name='txtColorFastness_Remarks' class='InputNoBorder questext2 ' style='width:95%'/>" & "&nbsp;</td>"
        sHTML &= "</tr>"

        sHTML &= "<tr>"
        sHTML &= "<td nowrap width='20%' style='height:22px' align='left' valign='middle' class='BorderLeft BorderRight BorderBottom questext2'>&nbsp;" & "Misprint" & "&nbsp;</td>"
        sHTML &= "<td nowrap width='20%' style='height:22px' align='left' valign='middle' class='BorderRight BorderBottom questext2'>&nbsp;" & "<select id='drpMisprint_Shell' name='drpMisprint_Shell' class='InputNoBorder questext2 ' style='width:95%'></select><input type='hidden' id='txtHidden_19' name='txtHidden_19' class='InputNoBorder questext2 ' value='' style='width:95%'/>" & "</td>"
        sHTML &= "<td nowrap width='20%' style='height:22px' align='left' valign='middle' class='BorderRight BorderBottom questext2'>&nbsp;" & "<select id='drpMisprint_Lining' name='drpMisprint_Lining' class='InputNoBorder questext2 ' style='width:95%'></select>" & "</td>"
        sHTML &= "<td nowrap width='20%'  style='height:22px'align='left' valign='middle' class='BorderRight BorderBottom questext2'>&nbsp;" & "<select id='drpMisprint_Other' name='drpMisprint_Other' class='InputNoBorder questext2 ' style='width:95%'></select>" & "</td>"
        sHTML &= "<td nowrap width='20%' align='left' valign='middle' class='BorderRight BorderBottom questext2'>&nbsp;" & "<input type='text' id='txtMisprint_Remarks' name='txtMisprint_Remarks' class='InputNoBorder questext2 ' style='width:95%'/>" & "&nbsp;</td>"
        sHTML &= "</tr>"

        sHTML &= "<tr>"
        sHTML &= "<td nowrap width='20%' style='height:22px' align='left' valign='middle' class='BorderLeft BorderRight BorderBottom questext2'>&nbsp;" & "Pilling" & "&nbsp;</td>"
        sHTML &= "<td nowrap width='20%' style='height:22px' align='left' valign='middle' class='BorderRight BorderBottom questext2'>&nbsp;" & "<select id='drpPilling_Shell' name='drpPilling_Shell' class='InputNoBorder questext2 ' style='width:95%'></select><input type='hidden' id='txtHidden_20' name='txtHidden_20' class='InputNoBorder questext2 ' value='' style='width:95%'/>" & "</td>"
        sHTML &= "<td nowrap width='20%' style='height:22px' align='left' valign='middle' class='BorderRight BorderBottom questext2'>&nbsp;" & "<select id='drpPilling_Lining' name='drpPilling_Lining' class='InputNoBorder questext2 ' style='width:95%'></select>" & "</td>"
        sHTML &= "<td nowrap width='20%'  style='height:22px'align='left' valign='middle' class='BorderRight BorderBottom questext2'>&nbsp;" & "<select id='drpPilling_Other' name='drpPilling_Other' class='InputNoBorder questext2 ' style='width:95%'></select>" & "</td>"
        sHTML &= "<td nowrap width='20%' align='left' valign='middle' class='BorderRight BorderBottom questext2'>&nbsp;" & "<input type='text' id='drpPilling_Remarks' name='drpPilling_Remarks' class='InputNoBorder questext2 ' style='width:95%'/>" & "&nbsp;</td>"
        sHTML &= "</tr>"

        sHTML &= "</table>"

        'sHTML &= "<tr>"
        'sHTML &= "<td nowrap width='5%' style='height:22px' align='left' valign='middle' class='BorderRight BorderBottom questext2'></td>"
        'sHTML &= "<td nowrap width='15%' style='height:22px' align='left' valign='middle' class='BorderRight BorderBottom questext2'></td>"
        'sHTML &= "<td nowrap width='15%' style='height:22px' align='left' valign='middle' class='BorderRight BorderBottom questext2'></td>"
        'sHTML &= "<td nowrap width='40%' style='height:22px' align='center' valign='middle' class='BorderRight BorderBottom questext2' colspan='5'>INSPECTION CRITERIA</td>"
        'sHTML &= "<td nowrap width='25%' style='height:22px' align='center' colspan='3' valign='middle' class='BorderRight BorderBottom questext2'><a class='1AncHomePage1' href='javascript:ItemDescription_AddRows()'>Add 增加</a></td>"
        'sHTML &= "</tr>"
        'sHTML &= "<tr>"
        'sHTML &= "<td nowrap width='5%' style='height:22px' align='center' valign='middle' class='BorderRight BorderBottom questext2'>SR. NO.</td>"
        'sHTML &= "<td nowrap width='15%' style='height:22px' align='center' valign='middle' class='BorderRight BorderBottom questext2'>DEFECT</td>"
        'sHTML &= "<td nowrap width='15%' style='height:22px' align='center' valign='middle' class='BorderRight BorderBottom questext2'>ROLL NO.</td>"
        'sHTML &= "<td nowrap width='8%' style='height:22px' align='center' valign='middle' class='BorderRight BorderBottom questext2'>0 - 3 inch</td>"
        'sHTML &= "<td nowrap width='8%' style='height:22px' align='center' valign='middle' class='BorderRight BorderBottom questext2'>3 - 6 inch</td>"
        'sHTML &= "<td nowrap width='8%' style='height:22px' align='center' valign='middle' class='BorderRight BorderBottom questext2'>6 - 9 inch</td>"
        'sHTML &= "<td nowrap width='8%' style='height:22px' align='center' valign='middle' class='BorderRight BorderBottom questext2'>9 - 12 inch</td>"
        'sHTML &= "<td nowrap width='8%' style='height:22px' align='center' valign='middle' class='BorderRight BorderBottom questext2'>Defective</td>"
        'sHTML &= "<td nowrap width='5%' style='height:22px' align='center' valign='middle' class='BorderRight BorderBottom questext2'>TOTAL</td>"
        'sHTML &= "<td nowrap width='15%' style='height:22px' align='center' valign='middle' class='BorderRight BorderBottom questext2'>REMARKS</td>"
        'sHTML &= "<td nowrap width='5%' style='height:22px' align='center' valign='middle' class='BorderRight BorderBottom questext2'>SELECT</td>"
        'sHTML &= "</tr>"
        'sHTML &= "<tr id='tab_2'>"
        'sHTML &= "<td nowrap width='5%' style='height:22px' align='center' valign='middle' class='BorderRight BorderBottom questext2'><input type='text' id='txtSRno_2' name='txtSRno_2' class='InputNoBorder questext2 ' value='1' style='width:95%'/><input type='hidden' id='txtHiddenRow_2' name='txtHiddenRow_2' style='width:95%'/></td>"
        'sHTML &= "<td nowrap width='15%' style='height:22px' align='center' valign='middle' class='BorderRight BorderBottom questext2'><Select id='DEFECT_2' runat='server'><option value=''/></option></Select></td>"
        'sHTML &= "<td nowrap width='15%' style='height:22px' align='center' valign='middle' class='BorderRight BorderBottom questext2'><input type='text' id='txtRollNo_2' name='txtRollNo_2' class='InputNoBorder questext2 ' style='width:95%'/></td>"
        'sHTML &= "<td nowrap width='8%' style='height:22px' align='center' valign='middle' class='BorderRight BorderBottom questext2'><input type='checkbox' id='chkOption1_2' name='chkOption1_2' onclick='javascript:count_Points(0);' value='1' checked:false /> <input type='text' id='txt_opt1_2' name='txt_opt1_2' value='1' class='InputNoBorder questext2' /></td>"
        'sHTML &= "<td nowrap width='8%' style='height:22px' align='center' valign='middle' class='BorderRight BorderBottom questext2'><input type='checkbox' id='chkOption2_2' name='chkOption2_2' onclick='javascript:count_Points(0);' value='2' checked:false /> <input type='text' id='txt_opt2_2' name='txt_opt2_2' value='2' class='InputNoBorder questext2' /></td>"
        'sHTML &= "<td nowrap width='8%' style='height:22px' align='center' valign='middle' class='BorderRight BorderBottom questext2'><input type='checkbox' id='chkOption3_2' name='chkOption3_2' value='3' onclick='javascript:count_Points(0);' checked:false /> <input type='text' id='txt_opt3_2' name='txt_opt3_2' value='3' class='InputNoBorder questext2' /></td>"
        'sHTML &= "<td nowrap width='8%' style='height:22px' align='center' valign='middle' class='BorderRight BorderBottom questext2'><input type='checkbox' id='chkOption4_2' name='chkOption4_2' value='4' onclick='javascript:count_Points(0);' checked:false /> <input type='text' id='txt_opt4_2' name='txt_opt4_2' value='4' class='InputNoBorder questext2'/></td>"
        'sHTML &= "<td nowrap width='8%' style='height:22px' align='center' valign='middle' class='BorderRight BorderBottom questext2'><input type='checkbox' id='chkOption5_2' name='chkOption5_2' value='4' onclick='javascript:count_Points(0);' checked:false /><input type='text' id='txt_opt5_2' name='txt_opt5_2' value='4'  class='InputNoBorder questext2' /></td>"
        'sHTML &= "<td nowrap width='5%' style='height:22px' align='center' valign='middle' class='BorderRight BorderBottom questext2'><input type='text' id='txt_Total_2' name='txt_Total_2' readonly class='InputNoBorder questext2' /></td>"
        'sHTML &= "<td nowrap width='15%' style='height:22px' align='center' valign='middle' class='BorderRight BorderBottom questext2'><input type='text' id='txtRemarksRoll_2' name='txtRemarksRoll_2' class='InputNoBorder questext2 '/></td>"
        'sHTML &= "<td nowrap width='5%' style='height:22px' align='center' valign='middle' class='BorderRight BorderBottom questext2'><input type='checkbox' id='chkOption6_2' name='chkOption6_2' checked:false onclick='javascript:count_Rolls(0);' /></td>"
        'sHTML &= "</tr>"

        ' intLoop = 0 : iPosition = -1 : iSr = 0dat
        'While intLoop < dtQRParam.Rows.Count
        '    If iPosition >= 0 And Val(dtQRParam.Rows(intLoop).Item("Position")) <> iPosition Then
        '        iSr = 0
        '        sHTML &= "<tr><td nowrap colspan='6' class='BorderTop yellow questext2'>&nbsp;"
        '        If IsNothing(DicCapFxn) Then : sHTML &= "more parameters..."
        '        Else : sHTML &= DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~299")
        '        End If
        '        sHTML &= "&nbsp;</td></tr>"
        '    End If
        '    iPosition = Val(dtQRParam.Rows(intLoop).Item("Position"))
        '    iApplicable = Val(dtQRParam.Rows(intLoop).Item("IsApplicable"))
        '    arrOptionValue = Split(Trim(dtQRParam.Rows(intLoop).Item("OptionValue")), ")S(")
        '    If arrOptionValue.Length < 2 Then ReDim Preserve arrOptionValue(1)
        '    blnHasOptions = Trim(dtQRParam.Rows(intLoop).Item("Caption")) <> "" And Trim(arrOptionValue(0)) <> ""
        '    strAnchor = "" : If intMode > 0 Then strAnchor = "<a class='questions' href='javascript:jsCallMasterForm(" & Chr(34) & "GEN_ENTRY" & Chr(34) & "," & Chr(34) & "555" & Chr(34) & "," & Chr(34) & "25" & Chr(34) & "," & Chr(34) & "301082000" & Chr(34) & "," & Chr(34) & dtQRParam.Rows(intLoop).Item("QRParamID") & Chr(34) & ");'>"

        '    sHTML &= "<tr>" : iSr += 1
        '    sHTML &= "<td nowrap width='1%' align='right' valign='middle' class='BorderRight BorderBottom'>&nbsp;" & iSr & ".&nbsp;</td>"
        '    sHTML &= "<td nowrap width='1%' align='left' valign='middle' class='BorderRight BorderBottom'>&nbsp;"
        '    sHTML &= "" & strAnchor & " " & Trim(dtQRParam.Rows(intLoop).Item("Name")) & "</a>&nbsp;"
        '    sHTML &= "<input type='hidden' id='hdQRParam_ID_" & intLoop & "' name='hdQRParam_ID_" & intLoop & "' value = '" & Trim(dtQRParam.Rows(intLoop).Item("pRowID")) & "' /> "
        '    sHTML &= "<input type='hidden' id='hdQRParam_QRParamID_" & intLoop & "' name='hdQRParam_QRParamID_" & intLoop & "' value = '" & Trim(dtQRParam.Rows(intLoop).Item("QRParamID")) & "' /> "
        '    sHTML &= "<input type='hidden' id='hdQRParam_QRParamName_" & intLoop & "' name='hdQRParam_QRParamName_" & intLoop & "' value = '" & FrontObject.FixJSText(Trim(dtQRParam.Rows(intLoop).Item("Name"))) & "' /> "
        '    sHTML &= "</td>"

        '    '' Applicability
        '    sHTML &= "<td nowrap width='1%' align='left' valign='middle' class='BorderRight BorderBottom'>"
        '    If Val(dtQRParam.Rows(intLoop).Item("PromptType")) < 1 Then
        '        sHTML &= "<input type='checkbox' id='chkQRParam_IsApplicable_" & intLoop & "' name='chkQRParam_IsApplicable_" & intLoop & "' value='1' " _
        '            & " " & IIf(iApplicable > 0, "checked", "") & " " & IIf(intMode > 0, "", " disabled ") & " " _
        '            & " onclick='javascript:QRParam_OnApplicableChecked(" & intLoop & ", false)' />"
        '        sHTML &= "<a class='questext' " & IIf(intMode > 0, "", " disabled ") & " " _
        '            & " href='javascript:QRParam_OnApplicableChecked(" & intLoop & ", true)' >Applicable</a>"
        '        sHTML &= "<input type='hidden' id='hdQRParam_IsApplicable_" & intLoop & "' name='hdQRParam_IsApplicable_" & intLoop & "' value = '" & iApplicable & "' /> "
        '    Else
        '        sHTML &= FrontObject.BuildHTMLRadioList("Yes~1|No~0", "QRParam_IsApplicable_" & intLoop, iApplicable, intMode > 0, "", _
        '            "javascript:QRParam_OnApplicableRadio(" & intLoop & ",##VALUE##)", True)
        '    End If
        '    sHTML &= "</td>"

        '    '' Caption
        '    sHTML &= "<td nowrap width='1%' nowrap align='right' valign='middle' class='BorderRight BorderBottom questext2'>&nbsp;&nbsp;&nbsp;"
        '    If blnHasOptions Then
        '        sHTML &= "<span class ='questext2' id='spnQRParam_Caption_" & intLoop & "' name='spnQRParam_Caption_" & intLoop & "' " _
        '                & " style='" & IIf(iApplicable > 0, "", "display:none;") & "' >" _
        '            & "" & Trim(dtQRParam.Rows(intLoop).Item("Caption")) & ":&nbsp;</span>"
        '    End If
        '    sHTML &= "&nbsp;</td>"

        '    '' Combo
        '    sHTML &= "<td width='20%' nowrap align='left' valign='middle' class='BorderRight BorderBottom questext2'>"
        '    If blnHasOptions Then
        '        strVal = "javascript:SetComboBoxByID(" & Chr(34) & "cboQRParam_Option_" & intLoop & "" & Chr(34) & "," & Chr(34) & "hdQRParam_Option_" & intLoop & "" & Chr(34) & ")"
        '        sHTML &= FrontObject.BuildHTMLCombo(Trim(arrOptionValue(0)), "cboQRParam_Option_" & intLoop, _
        '            Trim(Val(dtQRParam.Rows(intLoop).Item("OptionSelected"))), strVal, 0, intMode > 0, "95%", _
        '            IIf(iApplicable > 0, "", "display:none;"))
        '        sHTML &= "<input type='hidden' id='hdQRParam_Option_" & intLoop & "' name='hdQRParam_Option_" & intLoop & "' value='" & Val(dtQRParam.Rows(intLoop).Item("OptionSelected")) & "' /> "
        '        sHTML &= "<input type='hidden' id='hdQRParam_OptionValidation_" & intLoop & "' name='hdQRParam_OptionValidation_" & intLoop & "' value='" & Trim(arrOptionValue(1)) & "' /> "
        '    Else : sHTML &= "&nbsp;"
        '    End If
        '    sHTML &= "</td>"

        '    '' Remarks
        '    sHTML &= "<td width = '80%' nowrap align='left' valign='middle' class='BorderBottom'>&nbsp;"
        '    ' If blnHasOptions Then
        '    sHTML &= "<input type='text' id='txtQRParam_Remarks_" & intLoop & "' name='txtQRParam_Remarks_" & intLoop & "' " _
        '        & " " & IIf(intMode > 0, "", "readonly") & " " _
        '        & " value = '" & FrontObject.FixJSText(Trim(dtQRParam.Rows(intLoop).Item("Remarks"))) & "' " _
        '        & " class='InputBorder questext2' style='width:96%;' />"  '  " & IIf(iApplicable > 0, "", "display:none;") & "
        '    'Else : sHTML &= "&nbsp;"
        '    'End If
        '    sHTML &= "</td>"
        '    sHTML &= "</tr>"

        '    intLoop += 1
        'End While
        'sHTML &= "<tr>"
        'sHTML &= "<td nowrap width='20%' align='right' valign='middle' class='BorderTopSilver BorderLeftSilver'>&nbsp;" & "AUDIT" & "&nbsp;</td>"
        'sHTML &= "<td nowrap width='20%' align='right' valign='middle' class='BorderTopSilver BorderLeftSilver'>&nbsp;" & "SHELL" & "&nbsp;</td>"
        'sHTML &= "<td nowrap width='10%' align='right' valign='middle' class='BorderTopSilver BorderLeftSilver'>&nbsp;" & "LINING" & "&nbsp;</td>"
        'sHTML &= "<td nowrap width='50%' align='right' valign='middle' class='BorderTopSilver BorderLeftSilver' colspan='3'>&nbsp;" & "OTHER" & ".&nbsp;</td>"
        'sHTML &= "</tr>"

        'sHTML &= "<tr>"
        'sHTML &= "<td nowrap width='20%' align='right' valign='middle' class='BorderRight BorderBottom'>&nbsp;" & "Quantity Required" & "&nbsp;</td>"
        'sHTML &= "<td nowrap width='20%' align='right' valign='middle' class='BorderRight BorderBottom'>&nbsp;" & "" & "</td>"
        'sHTML &= "<td nowrap width='10%' align='right' valign='middle' class='BorderRight BorderBottom'>&nbsp;" & "" & "</td>"
        'sHTML &= "<td nowrap width='10%' align='right' valign='middle' class='BorderRight BorderBottom'>&nbsp;" & "" & "</td>"
        'sHTML &= "<td nowrap width='20%' align='right' valign='middle' class='BorderRight BorderBottom'>&nbsp;" & "Construction" & "&nbsp;</td>"
        'sHTML &= "<td nowrap width='20%' align='right' valign='middle' class='BorderRight BorderBottom'>&nbsp;" & "" & "</td>"
        'sHTML &= "</tr>"

        'sHTML &= "<tr>"
        'sHTML &= "<td nowrap width='20%' align='right' valign='middle' class='BorderRight BorderBottom'>&nbsp;" & "Quantity Inhouls" & "&nbsp;</td>"
        'sHTML &= "<td nowrap width='20%' align='right' valign='middle' class='BorderRight BorderBottom'>&nbsp;" & "" & "</td>"
        'sHTML &= "<td nowrap width='10%' align='right' valign='middle' class='BorderRight BorderBottom'>&nbsp;" & "" & "</td>"
        'sHTML &= "<td nowrap width='10%' align='right' valign='middle' class='BorderRight BorderBottom'>&nbsp;" & "" & "</td>"
        'sHTML &= "<td nowrap width='20%' align='right' valign='middle' class='BorderRight BorderBottom'>&nbsp;" & "Fabric Count" & "&nbsp;</td>"
        'sHTML &= "<td nowrap width='20%' align='right' valign='middle' class='BorderRight BorderBottom'>&nbsp;" & "" & "</td>"
        'sHTML &= "</tr>"

        'sHTML &= "<tr>"
        'sHTML &= "<td nowrap width='20%' align='right' valign='middle' class='BorderRight BorderBottom'>&nbsp;" & "Shrinkage" & "&nbsp;</td>"
        'sHTML &= "<td nowrap width='20%' align='right' valign='middle' class='BorderRight BorderBottom'>&nbsp;" & "" & "</td>"
        'sHTML &= "<td nowrap width='10%' align='right' valign='middle' class='BorderRight BorderBottom'>&nbsp;" & "" & "</td>"
        'sHTML &= "<td nowrap width='10%' align='right' valign='middle' class='BorderRight BorderBottom'>&nbsp;" & "" & "</td>"
        'sHTML &= "<td nowrap width='20%' align='right' valign='middle' class='BorderRight BorderBottom'>&nbsp;" & "Fabric Width" & "&nbsp;</td>"
        'sHTML &= "<td nowrap width='20%' align='right' valign='middle' class='BorderRight BorderBottom'>&nbsp;" & "" & "</td>"
        'sHTML &= "</tr>"

        'sHTML &= "<tr>"
        'sHTML &= "<td nowrap width='20%' align='right' valign='middle' class='BorderRight BorderBottom'>&nbsp;" & "No. Of Lot" & "&nbsp;</td>"
        'sHTML &= "<td nowrap width='20%' align='right' valign='middle' class='BorderRight BorderBottom'>&nbsp;" & "" & "</td>"
        'sHTML &= "<td nowrap width='10%' align='right' valign='middle' class='BorderRight BorderBottom'>&nbsp;" & "" & "</td>"
        'sHTML &= "<td nowrap width='10%' align='right' valign='middle' class='BorderRight BorderBottom'>&nbsp;" & "" & "</td>"
        'sHTML &= "<td nowrap width='20%' align='right' valign='middle' class='BorderRight BorderBottom'>&nbsp;" & "Spirality" & "&nbsp;</td>"
        'sHTML &= "<td nowrap width='20%' align='right' valign='middle' class='BorderRight BorderBottom'>&nbsp;" & "" & "</td>"
        'sHTML &= "</tr>"

        'sHTML &= "<tr>"
        'sHTML &= "<td nowrap width='20%' align='right' valign='middle' class='BorderRight BorderBottom'>&nbsp;" & "Rolls Inspected No." & "&nbsp;</td>"
        'sHTML &= "<td nowrap width='20%' align='right' valign='middle' class='BorderRight BorderBottom'>&nbsp;" & "" & "</td>"
        'sHTML &= "<td nowrap width='10%' align='right' valign='middle' class='BorderRight BorderBottom'>&nbsp;" & "" & "</td>"
        'sHTML &= "<td nowrap width='10%' align='right' valign='middle' class='BorderRight BorderBottom'>&nbsp;" & "" & "</td>"
        'sHTML &= "<td nowrap width='20%' align='right' valign='middle' class='BorderRight BorderBottom'>&nbsp;" & "" & "&nbsp;</td>"
        'sHTML &= "<td nowrap width='20%' align='right' valign='middle' class='BorderRight BorderBottom'>&nbsp;" & "" & "</td>"
        'sHTML &= "</tr>"
        'sHTML &= "</table>"
        Return sHTML
    End Function
    Public Function DisplayQRParamDetails(Optional ByVal bCheckPrint As Boolean = False) As String
        Dim sHTML, strVal, strAnchor, arrOptionValue() As String
        Dim intLoop, iSr, iPosition, iApplicable, iItemSpecific As Integer
        Dim blnHasOptions As Boolean

        If IsNothing(dtQRParam) OrElse dtQRParam.Rows.Count < 1 Then Return ""

        sHTML = "<input type='hidden' id='hdQRParam_SaveData' name='hdQRParam_SaveData' value = '' /> "
        sHTML &= "<table cellspacing='0' cellpadding='0' width='100%' border='0'>"

        intLoop = 0 : iPosition = -1 : iSr = 0 : iItemSpecific = 0
        While intLoop < dtQRParam.Rows.Count
            If iPosition >= 0 And Val(dtQRParam.Rows(intLoop).Item("Position")) <> iPosition Then
                iSr = 0
                sHTML &= "<tr><td nowrap colspan='6' class='BorderTop yellow questext2'>&nbsp;"
                If IsNothing(DicCapFxn) Then : sHTML &= "more parameters..."
                Else : sHTML &= DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~299")
                End If
                sHTML &= "&nbsp;</td></tr>"
            End If
            If Val(dtQRParam.Rows(intLoop).Item("ItemSpecific")) > 0 AndAlso Val(dtQRParam.Rows(intLoop).Item("ItemSpecific")) <> iItemSpecific Then
                iSr = 0
                sHTML &= "<tr><td nowrap colspan='6' class='BorderTop yellow questext2'>&nbsp;"
                sHTML &= "&nbsp;item specific..."
                sHTML &= "&nbsp;</td></tr>"
            End If
            iItemSpecific = Val(dtQRParam.Rows(intLoop).Item("ItemSpecific"))
            iPosition = Val(dtQRParam.Rows(intLoop).Item("Position"))
            iApplicable = Val(dtQRParam.Rows(intLoop).Item("IsApplicable"))
            arrOptionValue = Split(Trim(dtQRParam.Rows(intLoop).Item("OptionValue")), ")S(")
            If arrOptionValue.Length < 2 Then ReDim Preserve arrOptionValue(1)
            blnHasOptions = Trim(dtQRParam.Rows(intLoop).Item("Caption")) <> "" And Trim(arrOptionValue(0)) <> ""
            strAnchor = "" : If intMode > 0 Then strAnchor = "<a class='questions' href='javascript:jsCallMasterForm(" & Chr(34) & "GEN_ENTRY" & Chr(34) & "," & Chr(34) & "555" & Chr(34) & "," & Chr(34) & "25" & Chr(34) & "," & Chr(34) & "301082000" & Chr(34) & "," & Chr(34) & dtQRParam.Rows(intLoop).Item("QRParamID") & Chr(34) & ");'>"

            sHTML &= "<tr>" : iSr += 1
            sHTML &= "<td nowrap width='1%' align='right' valign='middle' class='BorderRight BorderBottom'>&nbsp;" & iSr & ".&nbsp;</td>"
            sHTML &= "<td nowrap width='1%' align='left' valign='middle' class='BorderRight BorderBottom'>&nbsp;"
            sHTML &= "" & strAnchor & " " & Trim(dtQRParam.Rows(intLoop).Item("Name")) & "</a>&nbsp;"
            sHTML &= "<input type='hidden' id='hdQRParam_ID_" & intLoop & "' name='hdQRParam_ID_" & intLoop & "' value = '" & Trim(dtQRParam.Rows(intLoop).Item("pRowID")) & "' /> "
            sHTML &= "<input type='hidden' id='hdQRParam_QRParamID_" & intLoop & "' name='hdQRParam_QRParamID_" & intLoop & "' value = '" & Trim(dtQRParam.Rows(intLoop).Item("QRParamID")) & "' /> "
            sHTML &= "<input type='hidden' id='hdQRParam_QRParamName_" & intLoop & "' name='hdQRParam_QRParamName_" & intLoop & "' value = '" & FrontObject.FixJSText(Trim(dtQRParam.Rows(intLoop).Item("Name"))) & "' /> "
            sHTML &= "<input type='hidden' id='hdQRParam_ItemSpecific_" & intLoop & "' name='hdQRParam_ItemSpecific_" & intLoop & "' value = '" & FrontObject.FixJSText(Trim(dtQRParam.Rows(intLoop).Item("ItemSpecific"))) & "' /> "
            sHTML &= "</td>"

            '' Applicability
            sHTML &= "<td nowrap width='1%' align='left' valign='middle' class='BorderRight BorderBottom'>"
            If Val(dtQRParam.Rows(intLoop).Item("PromptType")) < 1 Then
                sHTML &= "<input type='checkbox' id='chkQRParam_IsApplicable_" & intLoop & "' name='chkQRParam_IsApplicable_" & intLoop & "' value='1' " _
                    & " " & IIf(iApplicable > 0, "checked", "") & " " & IIf(intMode > 0, "", " disabled ") & " " _
                    & " onclick='javascript:QRParam_OnApplicableChecked(" & intLoop & ", false)' />"
                sHTML &= "<a class='questext' " & IIf(intMode > 0, "", " disabled ") & " " _
                    & " href='javascript:QRParam_OnApplicableChecked(" & intLoop & ", true)' >Applicable</a>"
                sHTML &= "<input type='hidden' id='hdQRParam_IsApplicable_" & intLoop & "' name='hdQRParam_IsApplicable_" & intLoop & "' value = '" & iApplicable & "' /> "
            Else
                sHTML &= FrontObject.BuildHTMLRadioList("Yes~1|No~0", "QRParam_IsApplicable_" & intLoop, iApplicable, intMode > 0, "", _
                    "javascript:QRParam_OnApplicableRadio(" & intLoop & ",##VALUE##)", True)
            End If
            sHTML &= "</td>"

            '' Caption
            'sHTML &= "<td nowrap width='1%' nowrap align='right' valign='middle' class='BorderRight BorderBottom questext2'>&nbsp;&nbsp;&nbsp;"
            'If blnHasOptions Then
            '    'sHTML &= "<span class ='questext2' id='spnQRParam_Caption_" & intLoop & "' name='spnQRParam_Caption_" & intLoop & "' " _
            '    '        & " style='" & IIf(iApplicable > 0, "", "display:none;") & "' >" _
            '    '    & "" & Trim(dtQRParam.Rows(intLoop).Item("Caption")) & ":&nbsp;</span>
            'End If
            'sHTML &= "&nbsp;</td>"

            ' Combo
            sHTML &= "<td width='20%' nowrap align='left' valign='middle' class='BorderRight BorderBottom questext2'>"
            If blnHasOptions Then
                strVal = "javascript:SetComboBoxByID(" & Chr(34) & "cboQRParam_Option_" & intLoop & "" & Chr(34) & "," & Chr(34) & "hdQRParam_Option_" & intLoop & "" & Chr(34) & ")"
                sHTML &= FrontObject.BuildHTMLCombo(Trim(arrOptionValue(0)), "cboQRParam_Option_" & intLoop, _
                    Trim(Val(dtQRParam.Rows(intLoop).Item("OptionSelected"))), strVal, 0, intMode > 0, "95%", _
                    IIf(iApplicable > 0, "", "display:none;"))
                sHTML &= "<input type='hidden' id='hdQRParam_Option_" & intLoop & "' name='hdQRParam_Option_" & intLoop & "' value='" & Val(dtQRParam.Rows(intLoop).Item("OptionSelected")) & "' /> "
                sHTML &= "<input type='hidden' id='hdQRParam_OptionValidation_" & intLoop & "' name='hdQRParam_OptionValidation_" & intLoop & "' value='" & Trim(arrOptionValue(1)) & "' /> "
            Else : sHTML &= "&nbsp;"
            End If
            sHTML &= "</td>"

            ' Image Count
            sHTML &= "<td nowrap width='1%' class='Bold XXSmall BorderBottom' align='center' valign='middle' >"
            If Trim(dtQRParam.Rows(intLoop).Item("QRPOItemHdrID")) <> "" AndAlso Trim(dtQRParam.Rows(intLoop).Item("Digitals")) <> "" Then
                sHTML &= "&nbsp;<a title='Show Images' class='AncHomePage' href=javascript:OpenImageBox('QRParam','" & Trim(dtQRParam.Rows(intLoop).Item("pRowID")) & "')>" & Trim(dtQRParam.Rows(intLoop).Item("Digitals")).Split(",").Length & " " & "</a>&nbsp;"
            End If
            sHTML &= "</td>"


            ' Upload Image Button
            sHTML &= "<td nowrap align='left' class='BorderRight BorderBottom questext2'>"
            If Not bCheckPrint AndAlso Trim(dtQRParam.Rows(intLoop).Item("ImageRequired")) = "1" AndAlso Trim(dtQRParam.Rows(intLoop).Item("QRPOItemHdrID")) <> "" Then
                If Trim(dtQRParam.Rows(intLoop).Item("pRowID")) <> "" AndAlso intMode > 0 Then
                    sHTML &= "<input type='button' class='InputButtonBorder XXSmall' id='btnUploadQRParamImg_" & intLoop & "' onclick=javascript:Upload_DigitalImages('QRParam','" & Trim(dtQRParam.Rows(intLoop).Item("pRowID")) & "','" & FrontObject.FixJSText(HttpUtility.UrlEncode(Trim(dtQRParam.Rows(intLoop).Item("Name")))) & "') name='btnUploadQRParamImg_" & intLoop & "' value='Upload Image' />"
                End If
            End If
            sHTML &= "&nbsp;</td>"


            '' Remarks
            sHTML &= "<td nowrap width='80%' align='left' valign='middle' class='BorderBottom'>&nbsp;"
            ' If blnHasOptions Then
            sHTML &= "<input type='text' id='txtQRParam_Remarks_" & intLoop & "' name='txtQRParam_Remarks_" & intLoop & "' " _
                & " " & IIf(intMode > 0, "", "readonly") & " " _
                & " value = '" & FrontObject.FixJSText(Trim(dtQRParam.Rows(intLoop).Item("Remarks"))) & "' " _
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

    Public Function SaveQRParamDetails(ByVal strQRHdrID As String, ByVal sSaveString As String) As Boolean
        Dim strQry, strNewID, arr(), arrRow() As String
        Dim intType As Integer
        If Trim(strQRHdrID) = "" OrElse Trim(sSaveString) = "" Then Return True

        arr = Split(sSaveString, "|~!")
        If IsNothing(arr) Then Return True

        For intType = 0 To arr.Length - 1
            arrRow = Split(arr(intType), "!~|")
            If arrRow.Length < 5 Then ReDim Preserve arrRow(4)
            strNewID = Trim(arrRow(0))

            If Trim(strNewID) = "" OrElse Trim(strNewID).Length < 10 Then
                strNewID = FrontObject.RetrieveInfo("QRQualiltyParameterFields", "QRHdrID = '" & Trim(strQRHdrID) & "' AND QualityParameterID='" & Trim(arrRow(1)) & "'", "pRowID")
            End If

            If Trim(strNewID) = "" Then
                strNewID = CommonFxn.GenerateNewID("QRQualiltyParameterFields")
                strQry = " INSERT INTO QRQualiltyParameterFields (pRowID, LocID, QRHdrID, QRPOItemHdrID, " & _
                    "        QualityParameterID, IsApplicable, OptionSelected, Remarks,  recEnable, recDirty, recAddDt, recDt, recAddUser, recUser, ItemSpecific)  " & _
                    " VALUES('" & strNewID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', '" & strQRHdrID & "', NULL,  " & _
                    " '" & Trim(arrRow(1)) & "', " & _
                    " " & IIf(Val(arrRow(2)) <= 0, "NULL", Val(arrRow(2))) & ",  " & _
                    " " & IIf(Val(arrRow(3)) <= 0, "NULL", Val(arrRow(3))) & ",  " & _
                    " " & IIf(Trim(arrRow(4)) = "", "NULL", "N'" & Replace(Trim(arrRow(4)), "'", "''") & "'") & ",  " & _
                    " 1, 1, getDate(), getdate(),'" & CommonFxn.User.ID & "','" & CommonFxn.User.ID & "', " & Trim(arrRow(5)) & ")"
            Else
                strQry = " UPDATE QRQualiltyParameterFields SET " & _
                    "   IsApplicable = " & IIf(Val(arrRow(2)) <= 0, "NULL", Val(arrRow(2))) & ",  " & _
                    "   OptionSelected = " & IIf(Val(arrRow(3)) <= 0, "NULL", Val(arrRow(3))) & ",  " & _
                    "   Remarks = " & IIf(Trim(arrRow(4)) = "", "NULL", "N'" & Replace(Trim(arrRow(4)), "'", "''") & "'") & ",  " & _
                    "   recDt=getdate(), recUser='" & CommonFxn.User.ID & "'  " & _
                    " WHERE pRowID = '" & strNewID & "' And QualityParameterID = '" & Trim(arrRow(1)) & "'  "
            End If
            If Trim(strQry) <> "" Then If CommonFxn.ExecuteQuery(strQry) < 0 Then Return False
        Next

        Return True
    End Function

    Public Function SaveQRParamDetails() As Boolean
        If IsNothing(dtQRParam) OrElse dtQRParam.Rows.Count < 1 Then Return True

        Dim intLoop As Integer
        Dim strQry, strNewID As String
        For intLoop = 0 To dtQRParam.Rows.Count - 1
            If Val(dtQRParam.Rows(intLoop).Item("recDirty")) > 0 Then
                If Trim(dtQRParam.Rows(intLoop).Item("pRowID")) = "" Then
                    strNewID = CommonFxn.GenerateNewID("QRQualiltyParameterFields")
                    strQry = " INSERT INTO QRQualiltyParameterFields (pRowID, LocID, QRHdrID, QRPOItemHdrID, " & _
                        "        QualityParameterID, IsApplicable, OptionSelected, Remarks,  recEnable, recDirty, recAddDt, recDt, recAddUser, recUser, ItemSpecific)  " & _
                        " VALUES('" & strNewID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', '" & strQRID & "', " & _
                        " " & IIf(Trim(strQRPOItemHdrID) = "", "NULL", "'" & strQRPOItemHdrID & "'") & ",  " & _
                        " '" & Trim(dtQRParam.Rows(intLoop).Item("QRParamID")) & "', " & _
                        " " & IIf(Val(dtQRParam.Rows(intLoop).Item("IsApplicable")) <= 0, "NULL", Val(dtQRParam.Rows(intLoop).Item("IsApplicable"))) & ",  " & _
                        " " & IIf(Val(dtQRParam.Rows(intLoop).Item("OptionSelected")) <= 0, "NULL", Val(dtQRParam.Rows(intLoop).Item("OptionSelected"))) & ",  " & _
                        " " & IIf(Trim(dtQRParam.Rows(intLoop).Item("Remarks")) = "", "NULL", "'" & Replace(Trim(dtQRParam.Rows(intLoop).Item("Remarks")), "'", "''") & "'") & ",  " & _
                        " 1, 1, getDate(), getdate(),'" & CommonFxn.User.ID & "','" & CommonFxn.User.ID & "', " & Trim(dtQRParam.Rows(intLoop).Item("ItemSpecific")) & ")"
                Else
                    strNewID = Trim(dtQRParam.Rows(intLoop).Item("pRowID"))
                    strQry = " UPDATE QRQualiltyParameterFields SET " & _
                        "   IsApplicable = " & IIf(Val(dtQRParam.Rows(intLoop).Item("IsApplicable")) <= 0, "NULL", Val(dtQRParam.Rows(intLoop).Item("IsApplicable"))) & ",  " & _
                        "   OptionSelected = " & IIf(Val(dtQRParam.Rows(intLoop).Item("OptionSelected")) <= 0, "NULL", Val(dtQRParam.Rows(intLoop).Item("OptionSelected"))) & ",  " & _
                        "   Remarks = " & IIf(Trim(dtQRParam.Rows(intLoop).Item("Remarks")) = "", "NULL", "'" & Replace(Trim(dtQRParam.Rows(intLoop).Item("Remarks")), "'", "''") & "'") & ",  " & _
                        "   recDt=getdate(), recUser='" & CommonFxn.User.ID & "'  " & _
                        " WHERE pRowID = '" & strNewID & "' "
                End If
                If Trim(strQry) <> "" Then If CommonFxn.ExecuteQuery(strQry) < 0 Then Return False
            End If
        Next
        Return True
    End Function

    Public Function GetQRParamDetails() As Boolean
        If IsNothing(dtQRParam) OrElse dtQRParam.Rows.Count < 1 Then Return False

        Dim arrRow(), arrType(), sVal As String
        Dim intType As Integer
        Dim dr0() As DataRow
        Dim blnDirty As Boolean

        sVal = Trim(HttpContext.Current.Request("hdQRParam_SaveData"))
        If Trim(sVal) = "" Then Return True

        arrType = Split(sVal, "|~!")
        If IsNothing(arrType) Then Return True
        blnDirty = False
        For intType = 0 To arrType.Length - 1
            arrRow = Split(arrType(intType), "!~|")
            If arrRow.Length < 6 Then ReDim Preserve arrRow(5)

            dr0 = dtQRParam.Select("QRParamID = '" & Trim(arrRow(1)) & "'")
            If dr0.Length > 0 Then
                If Val(dr0(0).Item("IsApplicable")) <> Val(arrRow(2)) _
                        Or Val(dr0(0).Item("OptionSelected")) <> Val(arrRow(3)) _
                        Or Trim(dr0(0).Item("Remarks")) <> Trim(arrRow(4)) Then
                    dr0(0).Item("IsApplicable") = Val(arrRow(2))
                    dr0(0).Item("OptionSelected") = Val(arrRow(3))
                    dr0(0).Item("Remarks") = Trim(arrRow(4))
                    dr0(0).Item("ItemSpecific") = Trim(arrRow(5))
                    dr0(0).Item("recDirty") = 1
                    blnDirty = True
                End If
            End If
        Next
        Return blnDirty
    End Function

    Public Function jsQRParamScript() As System.Text.StringBuilder
        Dim sScript As New System.Text.StringBuilder

        ' ------------ On Applicable --------------------------------------
        sScript.Append("function QRParam_OnApplicableChecked(iRow, bIsLabel) {" & vbNewLine)
        sScript.Append("    SetCheckBoxByID('chkQRParam_IsApplicable_' + iRow +'','hdQRParam_IsApplicable_' + iRow +'',bIsLabel);" & vbNewLine)
        sScript.Append("    QRParam_IfApplicable(iRow);" & vbNewLine)
        sScript.Append("}" & vbNewLine)
        ' -----------------------------------------------------------------

        ' ------------ On Applicable --------------------------------------
        sScript.Append("function QRParam_OnApplicableRadio(iRow, iSelected) {" & vbNewLine)
        sScript.Append("    SetRadioLabelByID('rdQRParam_IsApplicable_' + iRow +'','hdQRParam_IsApplicable_' + iRow +'',iSelected);" & vbNewLine)
        sScript.Append("    QRParam_IfApplicable(iRow);" & vbNewLine)
        sScript.Append("}" & vbNewLine)
        ' -----------------------------------------------------------------

        ' ------------ Show Objects ---------------------------------------
        sScript.Append("function QRParam_IfApplicable(iRow) {" & vbNewLine)
        sScript.Append("    var IsAppliable = getNumeric(GetValueByID('hdQRParam_IsApplicable_' + iRow +'')) > 0;" & vbNewLine)
        sScript.Append("    SetAttributeByID('spnQRParam_Caption_' + iRow +'', '', 'display', (IsAppliable ? '' : 'none'));" & vbNewLine)
        sScript.Append("    SetAttributeByID('cboQRParam_Option_' + iRow +'', '', 'display', (IsAppliable ? '' : 'none'));" & vbNewLine)
        ' sScript.Append("    SetAttributeByID('txtQRParam_Remarks_' + iRow +'', '', 'display', (IsAppliable ? '' : 'none'));" & vbNewLine)
        sScript.Append("}" & vbNewLine)
        ' -----------------------------------------------------------------

        ' ------------ Save Values  ---------------------------------------
        sScript.Append("function QRParam_SaveData(iStatus) { // 1 - Accept; 7 - Reject" & vbNewLine)
        sScript.Append("    var i, str = '', sRtn = '', strFldSep = '!~|', iApplicable = 0, iOption = 0, sRemarks = '', iValidation, aValidation, iItemSpecific;" & vbNewLine)

        If Not IsNothing(dtQRParam) AndAlso dtQRParam.Rows.Count > 0 Then
            sScript.Append("    for(i=0;i< " & dtQRParam.Rows.Count & "; i++) {" & vbNewLine)
            sScript.Append("        iApplicable = getNumeric(GetValueByID('hdQRParam_IsApplicable_' + i));" & vbNewLine)
            sScript.Append("        iOption =  getNumeric(GetValueByID('hdQRParam_Option_' + i));" & vbNewLine)
            sScript.Append("        sRemarks =  allTrim(GetValueByID('txtQRParam_Remarks_' + i));" & vbNewLine)
            sScript.Append("        if(iApplicable < 1) { iOption = 0; /* sRemarks = ''; */} " & vbNewLine)
            sScript.Append("        iItemSpecific =  getNumeric(GetValueByID('hdQRParam_ItemSpecific_' + i));" & vbNewLine)

            sScript.Append("        if(iStatus > 0 && iApplicable > 0) { " & vbNewLine)
            sScript.Append("            aValidation =  allTrim(GetValueByID('hdQRParam_OptionValidation_' + i)).split('|');" & vbNewLine)
            sScript.Append("            iValidation = 0; if(aValidation.length > iOption) iValidation = getNumeric(aValidation[iOption]);" & vbNewLine)
            sScript.Append("            if( (iStatus == 1 && iValidation == 1) || (iStatus == 7 && iValidation == 2)) { " & vbNewLine)
            sScript.Append("                sRtn += (IsBlank(sRtn) ? '' : '\n') " & vbNewLine)
            sScript.Append("                    + allTrim(GetValueByID('hdQRParam_QRParamName_' + i)) + ' : ' + allTrim(GetValueByID('cboQRParam_Option_' + i, 'cbo'));" & vbNewLine)
            sScript.Append("            }   // if Validation fails " & vbNewLine)
            sScript.Append("        }   // if iStatus" & vbNewLine)

            sScript.Append("        str += ((str == '') ? '' : '|~!')" & vbNewLine)
            sScript.Append("            + GetValueByID('hdQRParam_ID_' + i)" & vbNewLine)
            sScript.Append("            + strFldSep + GetValueByID('hdQRParam_QRParamID_' + i)" & vbNewLine)
            sScript.Append("            + strFldSep + iApplicable + strFldSep + iOption + strFldSep + sRemarks + strFldSep + iItemSpecific;" & vbNewLine)
            sScript.Append("    }   //for" & vbNewLine)
        End If

        sScript.Append("    SetValueByID('hdQRParam_SaveData', '', str);" & vbNewLine)
        sScript.Append("    return sRtn;" & vbNewLine)

        sScript.Append("}" & vbNewLine)
        ' -----------------------------------------------------------------

        Return sScript

    End Function

End Class