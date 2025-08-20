Namespace BuyerEaseBH
    Partial Class HelpFormUnitConversion
        Inherits System.Web.UI.Page
        Public CommonFxn As CommonLayer.Common
        Public FrontObject As BuyerEaseBH.FrontCommon
        Public Dataset As New DataSet
        Public TableCount As DataTable
        Dim sC1Win, strHelpValue, strNewHelpValue, strOptionID, strGenID As String

        Protected Sub Page_Load(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.Load
            Ajax.Utility.RegisterTypeForAjax(GetType(HelpFormUnitConversion))
            CommonFxn = Session("CommonFxn")
            strOptionID = Trim(Request("OptionID"))
            strGenID = Trim(Request("GenID"))
            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)
            sC1Win = Trim(Request("__gsC1Win"))
        End Sub
        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            BuildClientSideScript()
        End Sub

#Region " Save Data "
        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.ReadWrite)> _
        Public Function SaveUnitConversion(ByVal strUnit1ID As String, ByVal strUnit2ID As String, ByVal dblNumVal1 As Double) As String
            Dim strInsertQry, strUpdateQry1, strUpdateQry2, strGetCountQry As String
            Dim strRtn As String = ""
            If Trim(strUnit1ID) <> "" And Trim(strUnit2ID) <> "" And Trim(dblNumVal1) <> "" Then
                strGetCountQry = "Select IsNull(Min(v.recType),0) As recType " & _
                       " From ( " & _
                       " Select Count(*) as Cnt, 1 As recType " & _
                       " From GenDetailUnitConversion " & _
                       " Where UnitID1 = '" & strUnit1ID & "' And UnitID2 = '" & strUnit2ID & "'" & _
                       " Union All " & _
                       " Select Count(*) as Cnt, 2 As recType " & _
                       " From GenDetailUnitConversion " & _
                       " Where UnitID1 = '" & strUnit2ID & "' AND UnitID2 = '" & strUnit1ID & "'" & _
                       " ) v " & _
                       " Where v.Cnt > 0 "
                CommonFxn = HttpContext.Current.Session("CommonFxn")
                Dataset = CommonFxn.GetData(strGetCountQry)
                TableCount = Dataset.Tables(0)
                If TableCount.Rows(0).Item("recType") = 0 Then   'if recType Value = 0 then Insert
                    strInsertQry = "Insert Into GenDetailUnitConversion (UnitID1, UnitID2, numVal1, recAddDt, recUser, recDt, ediDt) " & _
                        " Values (" & _
                        " '" & strUnit1ID & "', '" & strUnit2ID & "', " & Format(dblNumVal1, "0.00##") & ", GetDate(), '" & Trim(CommonFxn.User.ID) & "', GetDate(), NULL)"
                    If (CommonFxn.ExecuteQuery(strInsertQry) < 0) Then
                        strRtn = "Could not Save!"
                    End If
                ElseIf TableCount.Rows(0).Item("recType") = 1 Then   'if recType Value = 1 Then Update but condition is UnitID1='UnitID1' and UnitID2='UnitID2'
                    strUpdateQry1 = "Update GenDetailUnitConversion Set numVal1 = '" & Format(dblNumVal1, "0.00##") & "', recUser = '" & Trim(CommonFxn.User.ID) & "', recDt = getDate() Where UnitID1 = '" & strUnit1ID & "' And UnitID2 = '" & strUnit2ID & "'"

                    If (CommonFxn.ExecuteQuery(strUpdateQry1) < 0) Then
                        strRtn = "Could not Update!"
                    End If
                ElseIf TableCount.Rows(0).Item("recType") = 2 Then   'if recType Value = 2 Then Update but condition is UnitID2='UnitID1' and UnitID1='UnitID2' (reciprocal)
                    strUpdateQry2 = "Update GenDetailUnitConversion Set numVal1 = '" & Format(dblNumVal1, "0.00##") & "', UnitID1 = '" & strUnit1ID & "', UnitID2 = '" & strUnit2ID & "', recUser = '" & Trim(CommonFxn.User.ID) & "', recDt = getDate() Where UnitID2 = '" & strUnit1ID & "' And UnitID1 = '" & strUnit2ID & "'"

                    If (CommonFxn.ExecuteQuery(strUpdateQry2) < 0) Then
                        strRtn = "Could not Update!"
                    End If
                End If
                
            End If
            Return strRtn
        End Function
#End Region

#Region " Display Dialog "
        Public Sub DisplayDialog()

            ' ----- Initializing variable to implement rights					
            Dim blnSaveDescription As Boolean
            blnSaveDescription = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "001")

            '-------------------------------------------------------------

            strHelpValue = "ShowHelpObject(this, " & Chr(34) & "Always" & Chr(34) & ", " & Chr(34) & "OnMouseOver" & Chr(34) & ", " _
                    & " " & "true" & ", " & Chr(34) & "##ICON##" & Chr(34) & ", " & Chr(34) & "##ICON##" & Chr(34) & ", ##SHOW##)"

            Response.Write("<table cellspacing ='1' cellpadding='1' width='100%' align='center' border='0' style='Padding-Top:20px;'>")
            Response.Write("<tr>")
            Response.Write("<td nowrap width='10%' align='left' class='questext2'>1&nbsp;Unit1 &nbsp; </td>")

            strNewHelpValue = Replace(strHelpValue, "##ICON##", "imgHelpUnit1")
            Response.Write("<td width='20%' class='BorderRightSilver BorderBottomSilver BorderLeftSilver BorderTopSilver' " _
                                    & "onmouseover='" & Replace(strNewHelpValue, "##SHOW##", "true") & "' onmouseout='" & Replace(strNewHelpValue, "##SHOW##", "false") & "' >")

            Response.Write("&nbsp;<input type='text' id='txtUnit1' name='txtUnit1' maxLength='100' readonly " & _
                                "value='' " & _
                                "class='InputNoBorder questext2 Bold' style='width:75%' />&nbsp;")

            Response.Write("<input type='hidden' id='hdUnit1ID' name='hdUnit1ID' value=''/>")
            'Response.Write("<td nowrap width='10%' colspan='1' align='right' class='questext2'> <input type='text' name='txtUnit1' id='txtUnit1ID' maxLength='100' readonly value='' class='InputNoBorder questext2 Bold' style='width:75%' /> &nbsp; <input type='hidden' id='hdUnit1ID' name='hdUnit1' value='' /> </td>")

            Response.Write("<img id='imgHelpUnit1' name='imgHelpUnit1' " & _
                          "style='cursor: pointer;" & IIf((CommonFxn.User.ScreenType = 0), "visibility:hidden", "") & "'  " & _
                          "onclick=" + Chr(34) + "javaScript:OpenUnit1Help()" + Chr(34) + "  " & _
                          "alt='Select Unit1' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/help.gif' />")

            Response.Write("</td>")
            Response.Write("<td nowrap width='5%' align='center' class='questext2'>&nbsp; = &nbsp; </td>")
            Response.Write("<td nowrap width='10%' align='center' class='questext2'>Description &nbsp;")

            Response.Write("<td nowrap width='15%' align='right' class='questext2'> <input type='text' name='txtDescription' id='txtDescriptionID' " & IIf(blnSaveDescription, " onblur='checkNumeric(this,0)' ", " readOnly ") & " style='width: 80px; text-align:right; />&nbsp; </td>")
            Response.Write("<td nowrap width='10%' align='left' class='questext2'> Unit2 &nbsp; </td>")

            strNewHelpValue = Replace(strHelpValue, "##ICON##", "imgHelpUnit2")
            Response.Write("<td width='20%' class='BorderRightSilver BorderBottomSilver BorderLeftSilver BorderTopSilver' " _
                                    & "onmouseover='" & Replace(strNewHelpValue, "##SHOW##", "true") & "' onmouseout='" & Replace(strNewHelpValue, "##SHOW##", "false") & "' >")

            Response.Write("&nbsp;<input type='text' id='txtUnit2' name='txtUnit2' maxLength='100' readonly " & _
                                "value='' " & _
                                "class='InputNoBorder questext2 Bold' style='width:75%' />&nbsp;")

            Response.Write("<input type='hidden' id='hdUnit2ID' name='hdUnit2ID' value=''/>")

            'Response.Write("<td nowrap width='10%' colspan='1' align='right' class='questext2'> <input type='text' name='txtUnit2' id='txtUnit2ID' maxLength='100' readonly value='' class='InputNoBorder questext2 Bold' style='width:75%' /> &nbsp; <input type='hidden' id='hdUnit2ID' name='hdUnit2' value='' /> </td>")

            Response.Write("<img id='imgHelpUnit2' name='imgHelpUnit2' " & _
                         "style='cursor: pointer;" & IIf((CommonFxn.User.ScreenType = 0), "visibility:hidden", "") & "'  " & _
                         "onclick=" + Chr(34) + "javaScript:OpenUnit2Help()" + Chr(34) + "  " & _
                         "alt='Select Unit2' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/help.gif' />")

            Response.Write("</td>")
            Response.Write("</tr>")

            Response.Write("<tr><td colspan='6' class='FourPX BorderTop'>&nbsp;</td></tr>")

            Response.Write("<tr>")
            Response.Write("<td align='center' class='questext2' colspan='6'>")
            Response.Write("<input id='btnSave' class='InputButtonBorder XXSmall' style='WIDTH: 60px; HEIGHT: 20px' type='submit' value='Save' name='btnSave' onclick='javascript:callsubmit()' />&nbsp;&nbsp;")
            Response.Write("<input id='btnExit' class='InputButtonBorder XXSmall' style='WIDTH: 60px; HEIGHT: 20px' type='button' value='Exit' name='btnExit' onclick='javascript:jsC1Window_Hide(" & Chr(34) & sC1Win & Chr(34) & ")' />")
            Response.Write("</td>")
            Response.Write("</tr>")
            Response.Write("</table>")

        End Sub
#End Region

#Region " Client Side Script "
        Protected Sub BuildClientSideScript()
            Dim sbScript As System.Text.StringBuilder
            sbScript = New System.Text.StringBuilder

            ' ----- Register AJAX --------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/common.ashx'></script>" & vbNewLine)
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/BuyerEaseBH.HelpFormUnitConversion,BuyerEaseBH.ashx'></script>" & vbNewLine)
            ' ----------------------------------------------------------

            ' ---- Include Script Files --------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("ProductJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/ProductJS.js")
            Page.ClientScript.RegisterClientScriptInclude("JavaScriptsJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/JavaScripts.js")
            '' ----------------------------------------------------------------------

            '' ---- Initiate JS -----------------------------------------------------
            sbScript.Append(" <script type='text/javascript' language='javascript'> " & vbNewLine)
            sbScript.Append("InitJS('HelpFormUnitConversion', HelpFormUnitConversion, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)
            '' ----------------------------------------------------------------------

            '---------- Start Help Section --------------------------------------------------------------------------------------------------
            sbScript.Append("//====== Helps ===========================================================" & vbNewLine & vbNewLine)
            sbScript.Append(" function OpenUnit1Help() {" & vbNewLine)
            sbScript.Append("   var jSearchOn = " & Chr(34) & "pGenRowID <> '" & Chr(34) & " + GetValueByID('hdUnit2ID') + " & Chr(34) & "'" & Chr(34) & ";" & vbNewLine)
            sbScript.Append("   jsOpenHelp('269','txtUnit1','hdUnit1ID','',jSearchOn)" & vbNewLine)
            sbScript.Append(" }" & vbNewLine)

            sbScript.Append(" function OpenUnit2Help() {" & vbNewLine)
            sbScript.Append("   var jSearchOn = " & Chr(34) & "pGenRowID <> '" & Chr(34) & " + GetValueByID('hdUnit1ID') + " & Chr(34) & "'" & Chr(34) & ";" & vbNewLine)
            sbScript.Append("   jsOpenHelp('269','txtUnit2','hdUnit2ID','',jSearchOn)" & vbNewLine)
            sbScript.Append(" }" & vbNewLine)
            '--------------------------------------------------------------------------------------------------------------------------------------

            '' ---- Call Submit -----------------------------------------------------
            sbScript.Append("function callsubmit() {" & vbNewLine)
            sbScript.Append("  if (AjaxObj == null) return;" & vbNewLine)
            sbScript.Append("   var sUnit1ConversionRow, sUnit2ConversionRow, sNumVal1, sRtnVal, sMsg = '';" & vbNewLine)

            'sbScript.Append("   if (IsBlank(GetValueByID('txtDescriptionID'))) {" & vbNewLine)
            'sbScript.Append("       alert('Description cannot be empty!'); " & vbNewLine)
            'sbScript.Append("       GetObjectByID('txtDescriptionID').focus();" & vbNewLine)
            'sbScript.Append("       return false;" & vbNewLine)
            'sbScript.Append("   }" & vbNewLine)

            sbScript.Append("  sUnit1ConversionRow = GetValueByID('hdUnit1ID'); " & vbNewLine)
            sbScript.Append("  sUnit2ConversionRow = GetValueByID('hdUnit2ID'); " & vbNewLine)
            sbScript.Append("  sNumVal1 = GetValueByID('txtDescriptionID'); " & vbNewLine)
            sbScript.Append("  if(sNumVal1 == 0) return;" & vbNewLine)
            sbScript.Append("  if(IsBlank(sUnit1ConversionRow) || IsBlank(sUnit2ConversionRow)) { " & vbNewLine)
            sbScript.Append("       alert('Please select Unit!'); " & vbNewLine)
            sbScript.Append("       return false;" & vbNewLine)
            sbScript.Append("   }" & vbNewLine)
            sbScript.Append("  sRtnVal = AjaxObj.SaveUnitConversion(sUnit1ConversionRow, sUnit2ConversionRow, sNumVal1);" & vbNewLine)
            sbScript.Append("  if (sRtnVal == null || sRtnVal.value == null)" & vbNewLine)
            sbScript.Append("    sMsg = 'Error.Could not Save';" & vbNewLine)
            sbScript.Append("  else {" & vbNewLine)
            sbScript.Append("    sMsg = sRtnVal.value; " & vbNewLine)
            sbScript.Append("    parent.window.parent.document.Form1.buttGo.click();" & vbNewLine)
            sbScript.Append("  }" & vbNewLine)
            sbScript.Append("  if(!IsBlank(sMsg)) alert(sMsg); " & vbNewLine)
            sbScript.Append("   jsC1Window_Hide('" & sC1Win & "');" & vbNewLine)


            sbScript.Append("   return true;" & vbNewLine)
            sbScript.Append("}" & vbNewLine)

            '' ----------------------------------------------------------------------


            '' ---- On Page Load ----------------------------------------------------
            sbScript.Append("function pload() {" & vbNewLine)
            If Not Page.IsPostBack Then
                If Trim(sC1Win) <> "" Then
                    sbScript.Append("   jsC1Window_SetAttribute('" & sC1Win & "', 'size', '100'); " & vbNewLine)
                    sbScript.Append("   jsC1Window_SetAttribute('" & sC1Win & "', 'center', ''); " & vbNewLine)
                    sbScript.Append("   jsC1Window_SetAttribute('" & sC1Win & "', 'title', 'Unit Conversion Help Form'); " & vbNewLine)
                Else
                    sbScript.Append("   jsSetWindowPosition(100, 50, true); " & vbNewLine)
                End If
            End If
            sbScript.Append("}" & vbNewLine)
            '' ----------------------------------------------------------------------

            sbScript.Append(" </script> " & vbNewLine)

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)

        End Sub
#End Region
    End Class

End Namespace
