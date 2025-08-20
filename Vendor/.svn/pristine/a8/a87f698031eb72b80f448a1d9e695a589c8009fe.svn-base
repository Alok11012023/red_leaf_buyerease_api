Imports Microsoft.VisualBasic
Imports DocumentFormat.OpenXml.Packaging
Imports DocumentFormat.OpenXml.Spreadsheet
Imports System.DataType
Imports System.IO
Namespace BuyerEaseBH

    Partial Class VendorRatingEntryV2
        Inherits System.Web.UI.Page
        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon
        Public DataSet, ds As New DataSet()
        Public dtHdr, dtFormConfig, dtVendorList, dtParameters, dtScore, dtRating As DataTable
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
            Ajax.Utility.RegisterTypeForAjax(GetType(VendorRatingEntryV2))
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

            Me.Title = "Vendor Rating Entry"
        End Sub

        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            dtFormConfig = FrontObject.GetFormConfig("ENQUIRYENTRY")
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
            blnApprove = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "047", strItemType)
            '---------------------------------------------------------------

            ' ======== Load Data ===================================================================
            strQry = "Select hdr.pRowID, hdr.recAddDt, Case hdr.Status When 0 Then 'Open' When 70 Then 'Approved' When 50 Then 'Cancelled' Else '' End As StatusDescr, " & vbNewLine & _
                " hdr.recDt, um.UserName As recUserName, hdr.Status, hdr.StartDt, hdr.EndDt, ISNULL(itm.ItemDescr,'') As Item, '' As Remarks, hdr.ItemID " & vbNewLine & _
                " From VendorRatingHdr hdr " & vbNewLine & _
                " Inner Join ItemMst itm On itm.pRowID = hdr.ItemID " & _
                " Inner Join UserMaster um On um.pUserID = hdr.recUser " & vbNewLine & _
                " Where hdr.pRowID = '" & Trim(strpRowID) & "' "
            '---------------------------------------------------------------

            DataSet = CommonFxn.GetData(strQry)
            dtHdr = DataSet.Tables(0)
            ' ======================================================================================

            '------- Set Datatable default values --------------------------
            If dtHdr.Rows.Count = 0 Then
                strpRowID = ""
                intMode = 1
                Drow = dtHdr.NewRow()
                Drow("Status") = 0
                Drow("StatusDescr") = ""
                Drow("Remarks") = ""
                Drow("recAddDt") = DateTime.Now
                Drow("StartDt") = DateTime.Now
                Drow("EndDt") = DateTime.Now
                Drow("Item") = Trim(Request("txtItem"))
                Drow("ItemID") = strItemID
                dtHdr.Rows.Add(Drow)
            Else
                iStatus = dtHdr.Rows(0)("Status")
                strItemID = dtHdr.Rows(0)("ItemID")
                ' Audit Trail
                strAuditLog = "Created on " & Microsoft.VisualBasic.Format(dtHdr.Rows(0).Item("recAddDt"), "MMM d, yyyy hh:mm tt") & " [Local Time]"
                If dtHdr.Rows(0).Item("recAddDt") < dtHdr.Rows(0).Item("recDt") Then
                    strAuditLog &= ", last modified on " & Microsoft.VisualBasic.Format(dtHdr.Rows(0).Item("recDt"), "MMM d, yyyy hh:mm tt")
                End If
                strAuditLog &= " by " & Trim(dtHdr.Rows(0).Item("recUserName"))
            End If
            '-------------------------------------------------------

            '------- Set Visibility ----------------------------------------
            btnUpdate.Visible = intMode > 0 And iStatus < 50
            btnApprove.Visible = blnApprove AndAlso intMode > 0 And iStatus < 50 AndAlso strpRowID <> ""
            btnPrint.Visible = intMode > 0 AndAlso strpRowID <> ""
            btnDownload.Visible = intMode > 0 AndAlso strpRowID <> ""
            'btnCopy.Visible = (strpRowID <> "") And btnUpdate.Visible
            '---------------------------------------------------------------
            If strItemID <> "" Then
                LoadVendorList()
            End If
            Return True
        End Function

        Protected Sub LoadVendorList()
            Dim strQry As String
            strQry = " Select ven.pRowID, ven.Name " & vbNewLine & _
                    " From AssoHeader ven " & vbNewLine & _
                    " Inner Join AssoProduct pro ON pro.AssoID = ven.pRowID " & vbNewLine & _
                    " Inner Join ItemMst itm ON itm.ProdID = pro.ProductID " & vbNewLine & _
                    " Where ven.AssociateTypeID = '02' And itm.pRowID = '" & strItemID & "' " & vbNewLine & _
                    " " & vbNewLine & _
                    " Union " & vbNewLine & _
                    " " & vbNewLine & _
                    " Select ven.pRowID, ven.Name " & vbNewLine & _
                    " From AssoHeader ven " & vbNewLine & _
                    " Inner Join POHdr On POHdr.VendorID = ven.pRowID " & vbNewLine & _
                    " Inner Join POItemHdr POIH ON POIH.POID = POHdr.pRowID " & vbNewLine & _
                    " Inner Join ItemMst itm ON itm.pRowID = POIH.ItemID " & vbNewLine & _
                    " Where ven.AssociateTypeID = '02' And itm.pRowID = '" & strItemID & "' "
            strQry &= "     " & Chr(253) & "        "
            strQry &= "Select pGenRowID, MainDescr, numVal1 As [Weight], numVal3 As MaxMarks From GenMst Where GenID = '605' And recEnable = 1 Order by numVal2"

            If strpRowID <> "" Then
                strQry &= " Select dtl.pRowID, dtl.VendorID, dtl.ParameterID, dtl.Score, 0 As Rating " & vbNewLine & _
                    " From VendorRatingDtl dtl " & vbNewLine & _
                    " Inner Join AssoHeader ven On ven.pRowID = dtl.VendorID" & vbNewLine & _
                    " Where dtl.VendorRatingHdrID = '" & strpRowID & "'"
            Else
                ' Load OnTime Shipment
                strQry &= " Select '' As pRowID, t.VendorID, 'SYS0000020' As ParameterID," & _
                        " Score = Case When t.ShipValue > 0 Then Round(((t.OnTimeValue / t.ShipValue) * 100),1) Else 0 End, 0 As Rating " & _
                        " From " & _
                        " ( " & _
                        "   Select POHdr.VendorID, POMIS.Value As ShipValue, " & _
                        "	OnTimeValue = Case When ISNULL(POItemHdr.ExtendedDt,ISNULL(POItemHdr.ConfirmDelDt,POMIS.Dt)) >= POMIS.Dt Then POMIS.Value Else 0 End " & _
                        "	From POMISSummary2 POMIS" & _
                        "   Inner Join POHdr on POHdr.pRowID = POMIS.POID" & _
                        "   Inner Join POItemHdr on POItemHdr.pRowID = POMIS.POItemHdrID" & _
                        "   Where 1=1 And POMIS.Status = 65 /*And POItemHdr.ItemID = '" & strItemID & "'*/ " & _
                        "   And POMIS.Dt >= '" & Request("txtStartDt1") & "' And POMIS.Dt <= '" & Request("txtEndDt1") & "'" & _
                        " )t "

                strQry &= "     Union All   "

                strQry &= " Select '' As pRowID, cHdr.VendorID, 'SYS0000021' As ParameterID, " & vbNewLine & _
                        " Score = Case When t.ShipValue > 0 Then ((ISNULL(cHdr.ClaimAmt,0) * ISNULL(gdCurr.ConvUS,1)) / t.ShipValue) * 100 Else 0 End, " & vbNewLine & _
                        " 0 As Rating " & vbNewLine & _
                        " From ClaimHdr cHdr " & vbNewLine & _
                        " Inner Join AssoHeader ven On ven.pRowID = cHdr.VendorID " & vbNewLine & _
                        " Inner Join " & vbNewLine & _
                        " (" & vbNewLine & _
                        "       Select cHdr.pRowID, Sum(POMIS.Value * ISNULL(gdCurrInv.ConvUS,1)) As ShipValue" & vbNewLine & _
                        "       From POMISSummary2 POMIS " & vbNewLine & _
                        "       Inner Join POHdr on POHdr.pRowID = POMIS.POID " & vbNewLine & _
                        "       Inner Join POItemHdr POIH On POIH.POID = POHdr.pRowID " & vbNewLine & _
                        "       Inner Join InvoicePoDtl iDtl On iDtl.POItemHdrID = POIH.pRowID " & vbNewLine & _
                        "       Inner Join InvoiceHdr iHdr On iHdr.pRowID = iDtl.InvHdrID " & vbNewLine & _
                        "       Inner Join ClaimInv cInv On cInv.InvID = iHdr.pRowID " & vbNewLine & _
                        "       Inner Join ClaimHdr cHdr On cHdr.pRowID = cInv.ClaimHdrID " & vbNewLine & _
                        "       Left Join GenCurrecyMst gdCurrInv on gdCurrInv.GenRowID = ISNULL(iHdr.CurrencyID,'') " & _
                        " 	        And gdCurrInv.pRowID in (Select Top 1 gdCurr1.pRowID From GenCurrecyMst gdCurr1 " & _
                        " 			Where gdCurr1.GenRowID = gdCurrInv.GenRowID " & _
                        "               And gdCurrInv.ConvUS > 0 " & _
                        "               And gdCurr1.ConvDate <= POMIS.Dt " & _
                        "           Order by ConvDate Desc) " & _
                        "       Where 1=1 And POMIS.Status = 65 " & vbNewLine & _
                        "   And POMIS.Dt >= '" & Request("txtStartDt1") & "' And POMIS.Dt <= '" & Request("txtEndDt1") & "'" & _
                        "       Group By cHdr.pRowID " & vbNewLine & _
                        " ) t On t.pRowID = cHdr.pRowID " & vbNewLine & _
                        " Left Join GenCurrecyMst gdCurr on gdCurr.GenRowID = ISNULL(cHdr.Currency,'') " & _
                        " 	And gdCurr.pRowID in (Select Top 1 gdCurr1.pRowID From GenCurrecyMst gdCurr1 " & _
                        " 			Where gdCurr1.GenRowID = gdCurr.GenRowID " & _
                        "               And gdCurr.ConvUS > 0 " & _
                        "               And gdCurr1.ConvDate <= cHdr.ClaimDt " & _
                        "           Order by ConvDate Desc) "
            End If

            ' =================== Build Rating Queries ================================================================
            strQry &= "           " & Chr(253) & "            " & _
                " Select GreaterThanValue, LessThanValue, Rating, ParameterID " & _
                " From VendorRatingConfig "
            ' =========================================================================================================

            ds = CommonFxn.GetData(strQry)

            dtVendorList = ds.Tables(0)
            iVendorCount = dtVendorList.Rows.Count

            dtParameters = ds.Tables(1)
            iParameterCount = dtParameters.Rows.Count

            dtScore = ds.Tables(2)

            dtRating = ds.Tables(3)

        End Sub

#End Region

#Region " Display Data "
        Public Sub DisplayRating()
            If strpRowID = "" And strItemID = "" Then Return
            Dim dr() As DataRow
            Dim dblVal As Single
            Dim sVal, sVendorID, sParamaterID As String
            Dim dblWeightedScore(), dblRating As Double
            Dim dblTotalWeight As Double

            ReDim dblWeightedScore(dtVendorList.Rows.Count)
            dblTotalWeight = 0

            ' ----- Heading for Printing ----
            Write("<div id='dvHeading' class='questext2' style='display:none;'><b>")
            Write("Vendor Rating for the period " & Convert.ToDateTime(dtHdr.Rows(0)("StartDt")).ToString("dd-MMM-yyyy") & " to " & Convert.ToDateTime(dtHdr.Rows(0)("EndDt")).ToString("dd-MMM-yyyy") & " for (" & dtHdr.Rows(0)("Item") & ")</b><br/><br/></div>")
            ' -------------------------------

            Write("<table id='tblRating' width='100%' cellpadding='2' cellspacing='0' border='" & IIf(isDownload, "1", "0") & "' bordercolor='silver'>")

            ' ----- Heading (Vendor Name) -----
            Write("<tr class='silver' height='30'>")
            Write("<td rowspan='2' class='BorderTopSilver BorderBottomSilver BorderLeftSilver questext2'><b>S.No</b></td>")
            Write("<td rowspan='2' class='BorderTopSilver BorderBottomSilver BorderLeftSilver questext2'><b>Parameters</b></td>")
            Write("<td colspan='" & dtVendorList.Rows.Count & "' align='center' class='BorderTopSilver BorderRightSilver BorderBottomSilver BorderLeftSilver questext2'><b>Vendors</b></td>")
            Write("</tr>")
            Write("<tr class='silver' height='24'>")
            For i = 0 To dtVendorList.Rows.Count - 1
                Write("<td align='center' class='BorderBottomSilver " & IIf(i >= dtVendorList.Rows.Count - 1, "BorderRightSilver", "") & " BorderLeftSilver questext2'><b>" & dtVendorList.Rows(i)("Name") & "</b></td>")
            Next
            Response.Write("</tr>")
            ' ---------------------------------


            ' ----- Data ----------------------
            For i = 0 To dtParameters.Rows.Count - 1
                sParamaterID = dtParameters.Rows(i)("pGenRowID").ToString().Trim()

                Write("<tr height='24'>")
                Write("<td align='center' class='BorderBottom BorderLeftSilver questext2'>" & (i + 1) & "</td>")
                Write("<td nowrap class='BorderBottom BorderLeft questext2'>" & dtParameters.Rows(i)("MainDescr") & IIf(dtParameters.Rows(i)("pGenRowID").ToString().Substring(0, 3) = "SYS", " &nbsp;&nbsp;<i style='font-size:10px;'>(System Defined)</i>", "") & "</td>")
                Write("<td colspan='" & dtVendorList.Rows.Count & "' class='BorderBottom BorderLeft BorderRightSilver questext2'></td>")
                Write("</tr>")

                ' Facts
                Write("<tr height='24'>")
                Write("<td align='right' class='BorderBottom BorderLeftSilver questext2'></td>")
                Write("<td class='BorderBottom BorderLeft questext2' style='padding-left:30px;'>Facts</td>")
                For j = 0 To dtVendorList.Rows.Count - 1
                    Write("<td align='center' class='BorderBottom " & IIf(j >= dtVendorList.Rows.Count - 1, "BorderRightSilver", "") & " BorderLeft questext2'>")
                    dr = dtScore.Select("ParameterID = '" & sParamaterID & "' And VendorID = '" & Trim(dtVendorList.Rows(j)("pRowID")) & "'")
                    dblVal = 0 : sVal = ""
                    If dr.Length > 0 Then
                        dblVal = Val(dr(0)("Score"))
                    End If
                    Write("<input type='text' class='InputNoBorder questext2' " & IIf(dtParameters.Rows(i)("pGenRowID").ToString().Substring(0, 3) = "SYS", " readonly", "") & " onblur='javascript:ValidateRating(this," & dtParameters.Rows(i)("MaxMarks") & ")' style='width:70px;text-align:right' id='txtScore_" & i.ToString() & "_" & j.ToString() & "' value=" & dblVal & " />")
                    Write("</td>")
                Next
                Write("</tr>")


                ' Rating
                Write("<tr height='24'>")
                Write("<td align='center' class='BorderBottom BorderLeftSilver questext2'></td>")
                Write("<td class='BorderBottom BorderLeft questext2' style='padding-left:30px;'>Rating</td>")
                For j = 0 To dtVendorList.Rows.Count - 1
                    sVendorID = dtVendorList.Rows(j)("pRowID").ToString().Trim()
                    dr = dtScore.Select("ParameterID = '" & sParamaterID & "' And VendorID = '" & sVendorID & "'")
                    dblVal = 0 : sVal = ""
                    If dr.Length > 0 Then
                        dblVal = Val(dr(0)("Score"))
                        sVal = dr(0)("pRowID").ToString().Trim()
                    End If

                    dblVal = GetRating(dtParameters.Rows(i)("pGenRowID").ToString(), dblVal)
                    dblWeightedScore(j) += dblVal * Math.Max(1, Val(dtParameters.Rows(i)("Weight")))
                    If (dr.Length > 0) Then
                        dr(0)("Rating") = dblVal    ' Store rating in dtScore table for computation of Product (Rating * Weight)
                    Else
                        Dim NewRow As DataRow = dtScore.NewRow()
                        NewRow("ParameterID") = sParamaterID
                        NewRow("VendorID") = sVendorID
                        NewRow("Rating") = dblVal
                        dtScore.Rows.Add(NewRow)
                    End If

                    Write("<td align='center' class='BorderBottom " & IIf(j >= dtVendorList.Rows.Count - 1, "BorderRightSilver", "") & " BorderLeft questext2'>")

                    If isDownload Then
                        Write(dblVal)
                    Else
                        Write("<input type='text' class='InputNoBorder questext2' " & IIf(dtParameters.Rows(i)("pGenRowID").ToString().Substring(0, 3) = "SYS", " readonly", " readonly") & " style='width:70px;text-align:right' id='txtRating_" & i.ToString() & "_" & j.ToString() & "' value=" & dblVal & " />")
                        Write("<input type='hidden' id='hdRating_ID_" & i.ToString() & "_" & j.ToString() & "' value='" & sVal & "'>")
                        Write("<input type='hidden' id='hdRating_VendorID_" & i.ToString() & "_" & j.ToString() & "' value='" & sVendorID & "'>")
                        Write("<input type='hidden' id='hdRating_ParameterID_" & i.ToString() & "_" & j.ToString() & "' value='" & sParamaterID & "'>")
                    End If

                    Write("</td>")
                Next

                Write("</tr>")

                ' Weight
                Write("<tr height='24'>")
                Write("<td align='right' class='BorderBottom BorderLeftSilver questext2'></td>")
                Write("<td class='BorderBottom BorderLeft questext2' style='padding-left:30px;'>Weight</td>")
                For j = 0 To dtVendorList.Rows.Count - 1
                    Write("<td align='center' class='BorderBottom " & IIf(j >= dtVendorList.Rows.Count - 1, "BorderRightSilver", "") & " BorderLeft questext2'>")
                    Write("<input type='text' class='InputNoBorder questext2' readonly value='" & Val(dtParameters.Rows(i)("Weight")).ToString("0") & "' style='width:70px;text-align:right' id='txtWeight_" & i.ToString() & "_" & j.ToString() & "' /> ")
                    Write("</td>")
                Next
                Write("</tr>")

                ' Product
                Write("<tr height='24'>")
                Write("<td align='center' class='BorderBottom BorderLeftSilver questext2'></td>")
                Write("<td nowrap class='BorderBottom BorderLeft questext2' style='padding-left:30px;'>Product (Rating * Weight)</td>")
                For j = 0 To dtVendorList.Rows.Count - 1
                    sVendorID = dtVendorList.Rows(j)("pRowID").ToString().Trim()
                    dr = dtScore.Select("ParameterID = '" & sParamaterID & "' And VendorID = '" & sVendorID & "'")
                    dblVal = 0
                    If (dr.Length > 0) Then
                        dblVal = Val(dr(0)("Rating")) * Val(dtParameters.Rows(i)("Weight"))
                    End If
                    Write("<td align='center' class='BorderBottom " & IIf(j >= dtVendorList.Rows.Count - 1, "BorderRightSilver", "") & " BorderLeft questext2'>")
                    Write("<input type='text' class='InputNoBorder questext2' readonly value='" & dblVal.ToString("0") & "' style='width:70px;text-align:right' id='txtProduct_" & i.ToString() & "_" & j.ToString() & "' /> ")
                    Write("</td>")
                Next
                Write("</tr>")

            Next
            ' ---------------------------------


            ' ----- Footer --------------------
            ' Total Weighted Score
            Write("<tr  class='silver' height='24'>")
            dblTotalWeight = Math.Max(1, dtParameters.Compute("Sum(Weight)", ""))
            Write("<td class='BorderBottomSilver BorderTopSilver BorderLeftSilver'></td>")
            Write("<td class='BorderBottomSilver BorderTopSilver BorderLeftSilver questext2'><b>Total Product</b></td>")
            For j = 0 To dtVendorList.Rows.Count - 1
                Write("<td align='center' class='BorderBottomSilver " & IIf(j >= dtVendorList.Rows.Count - 1, "BorderRightSilver", "") & " BorderTopSilver BorderLeftSilver questext2'><b>")
                Write("<span style='width:70px;text-align:right; display:block;'>" & Val(dblWeightedScore(j)).ToString("0.#") & "</span>")
                Write("</b></td>")
            Next
            Write("</tr>")

            ' Total Product (Facts * Weight)
            Write("<tr  class='silver' height='24'>")
            dblTotalWeight = Math.Max(1, dtParameters.Compute("Sum(Weight)", ""))
            Write("<td class='BorderBottomSilver BorderLeftSilver'></td>")
            Write("<td class='BorderBottomSilver BorderLeftSilver questext2'><b>Total Weight</b></td>")
            For j = 0 To dtVendorList.Rows.Count - 1
                Write("<td align='center' class='BorderBottomSilver " & IIf(j >= dtVendorList.Rows.Count - 1, "BorderRightSilver", "") & " BorderLeftSilver questext2'><b>")
                Write("<span style='width:70px;text-align:right; display:block;'>" & Val(dblTotalWeight).ToString("0.#") & "</span>")
                Write("</b></td>")
            Next
            Write("</tr>")

            ' Final Rating
            Write("<tr  class='silver' height='24'>")
            dblTotalWeight = Math.Max(1, dtParameters.Compute("Sum(Weight)", ""))
            Write("<td class='BorderBottomSilver BorderLeftSilver'></td>")
            Write("<td class='BorderBottomSilver BorderLeftSilver questext2'><b>Final Rating</b></td>")
            For j = 0 To dtVendorList.Rows.Count - 1
                Write("<td align='center' class='BorderBottomSilver " & IIf(j >= dtVendorList.Rows.Count - 1, "BorderRightSilver", "") & " BorderLeftSilver questext2'><b>")
                Write("<span style='width:70px;text-align:right; display:block;'>" & Val(dblWeightedScore(j) / dblTotalWeight).ToString("0.#") & "</span>")
                Write("</b></td>")
            Next
            Write("</tr>")
            ' ---------------------------------

            Write("</table>")
            Write("<br/><br/>")

        End Sub

        Private Sub Write(ByVal value As String)
            If isDownload Then
                sw.Write(value)
            Else
                Response.Write(value)
            End If
        End Sub

        Private Function GetRating(ByVal ParameterID As String, ByVal Marks As Double) As Int16
            Dim rating As Int16
            rating = 0
            If dtRating.Rows.Count > 0 Then
                ' Fill Diff Column
                'Dim i As Int16
                'For i = 0 To dtRating.Rows.Count - 1
                '    dtRating.Rows(i)("Diff") = pAge - Val(dtRating.Rows(i)("Value"))
                'Next
                Dim dr = dtRating.Select("ParameterID = '" & ParameterID & "' And (" & Marks & " >= GreaterThanValue And " & Marks & " <= LessThanValue)", "Rating Desc")
                If dr.Length > 0 Then
                    rating = Val(dr(0)("Rating"))
                End If
            End If
            Return rating
        End Function
#End Region

#Region " Download Report "
        Private Sub btnDownload_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnDownload.ServerClick
            isDownload = True
            DownloadReport()
        End Sub

        Sub DownloadReport()
            Dim strPath, strFile As String
            strPath = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationPath) & "Temp\"
            strFile = "VendorRating_" & strpRowID & "_" & "_" & Now.ToString("yyyyMMddhhmmss") & ".xls"

            Dim fs As FileStream
            fs = New FileStream(strPath & strFile, FileMode.OpenOrCreate, FileAccess.ReadWrite)
            Me.sw = New StreamWriter(fs)

            FillDetail()
            DisplayRating()

            Me.sw.Close()
            Me.sw.Dispose()

            strPath = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Temp/"
            Response.ContentType = "application/vnd.ms-excel"
            Response.Redirect(strPath & strFile)

        End Sub
#End Region


#Region " Save Data "
        Private Sub btnUpdate_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnUpdate.ServerClick
            Dim strQry, strEnqNo As String
            Dim blnItemDirty, blnItemListDirty As Boolean

            ' -- Get The Values From Datatable -----------------------------------
            strQry = "" : blnItemDirty = Trim(strpRowID) = ""
            If blnEditItem Or Trim(strpRowID) = "" Then
                blnItemDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "Remarks", Request("Remarks"), blnItemDirty)
                blnItemDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "StartDt", Request("txtStartDt"), blnItemDirty, "D")
                blnItemDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "EndDt", Request("txtEndDt"), blnItemDirty, "D")
            End If
            ' --------------------------------------------------------------------

            blnItemListDirty = GetRatingList()

            strQry = "Select pRowID From VendorRatingHdr hdr " & _
                      "Where hdr.ItemID ='" & Trim(strItemID) & "' " & _
                      " And hdr.StartDt = '" & dtHdr.Rows(0)("StartDt") & "'" & _
                      " And hdr.EndDt = '" & dtHdr.Rows(0)("EndDt") & "'" & _
                      "And hdr.pRowID <> '" & strpRowID & "' "
            ds = CommonFxn.GetData(strQry)
            If ds.Tables(0).Rows.Count > 0 Then
                ErrorCode2Msg("Vendor Rating already exists for the item for selected period!")
                Exit Sub
            End If

            ' ------------------------------------------------------------------------------------------
            ' --- Save Records ---------------------------------------------------
            If CommonFxn.ExecuteQuery("BEGIN TRAN") < 0 Then ErrorCode2Msg("Unable To Connect To The Database") : Exit Sub

            If blnItemDirty Then
                If Trim(strpRowID) = "" Or intMode = 1 Then
                    'Generate New pRowID
                    strpRowID = CommonFxn.GenerateNewID("VendorRatingHdr")
                    strQry = " Insert into VendorRatingHdr (pRowID, LocID, ItemID, StartDt, EndDt, Remarks, recUser, recAddUser) " & _
                        " Values ('" & strpRowID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                        " '" & strItemID & "', " & _
                        " " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("StartDt"))) & "," & _
                        " " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("EndDt"))) & "," & _
                        "'" & Replace(dtHdr.Rows(0).Item("Remarks"), "'", "''") & "', " & _
                        " '" & CommonFxn.User.ID & "','" & CommonFxn.User.ID & "')"
                    If CommonFxn.ExecuteQuery(strQry, strpRowID, "Insertion", "Vendor Rating") < 0 Then
                        strpRowID = ""
                        CommonFxn.ExecuteQuery("ROLLBACK TRAN")
                        ErrorCode2Msg("Could not insert header record!")
                        Exit Sub
                    End If
                Else
                    strQry = "Update VendorRatingHdr Set " & _
                        " Remarks='" & Replace(dtHdr.Rows(0).Item("Remarks"), "'", "''") & "', " & _
                        " StartDt = " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("StartDt"))) & "," & _
                        " EndDt = " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("EndDt"))) & "," & _
                        " recUser ='" & CommonFxn.User.ID & "', recDt=getdate() " & _
                        " Where pRowID='" & strpRowID & "' "
                    If CommonFxn.ExecuteQuery(strQry, strpRowID, "Updation", "Vendor Rating") < 0 Then
                        CommonFxn.ExecuteQuery("ROLLBACK TRAN")
                        ErrorCode2Msg("Could not update Enquiry Header record!")
                        Exit Sub
                    End If
                End If
            End If
            ' --------------------------------------------------------------------


            ' --- Save Item List--------------------------------------------------
            If Trim(strpRowID) <> "" And blnItemListDirty Then
                If Not SaveRatingList() Then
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

        Private Sub btnAddItem_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnAddItem.ServerClick
            FrontObject.SetValueToDataRow(dtHdr.Rows(0), "StartDt", Request("txtStartDt1"), True, "D")
            FrontObject.SetValueToDataRow(dtHdr.Rows(0), "EndDt", Request("txtEndDt1"), True, "D")
        End Sub

        Private Sub btnApprove_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnApprove.ServerClick
            Dim strQry As String
            strQry = "Update VendorRatingHdr Set Status = 70 Where pRowID = '" & strpRowID & "'"
            CommonFxn.ExecuteQuery(strQry)

            FillDetail()
            intAction = 1
            ErrorCode2Msg("")
        End Sub

        Private Sub ErrorCode2Msg(ByVal int0ErrMsg As String)
            lblErrorMsg.Visible = IIf(Trim(int0ErrMsg) = "", False, True)
            lblErrorMsg.Text = Trim(int0ErrMsg)
        End Sub

        Private Function SaveRatingList() As Boolean
            Dim i As Integer
            Dim strQry, sNewID As String

            For i = 0 To dtScore.Rows.Count - 1
                If Trim(dtScore.Rows(i).Item("pRowID")) = "" Then
                    'If dtScore.Rows(i).Item("IsSelected") < 1 Then Continue For

                    sNewID = CommonFxn.GenerateNewID("VendorRatingDtl")

                    strQry = "Insert into VendorRatingDtl (pRowID, LocID, VendorRatingHdrID, VendorID, ParameterID, Score, recUser, recAddUser) " & _
                        " Values( " & _
                        " '" & sNewID & "', " & _
                        " '" & CommonFxn.ApplicationValues.Item("Location") & "'," & _
                        " '" & strpRowID & "'," & _
                        " '" & dtScore.Rows(i).Item("VendorID") & "', " & _
                        " '" & dtScore.Rows(i).Item("ParameterID") & "', " & _
                        " '" & dtScore.Rows(i).Item("Score") & "', " & _
                        " '" & CommonFxn.User.ID & "','" & CommonFxn.User.ID & "' " & _
                        " )"

                    If CommonFxn.ExecuteQuery(strQry) < 0 Then
                        ErrorCode2Msg("Could not insert Rating List")
                        Return False
                    End If
                Else
                    strQry = "Update VendorRatingDtl Set " & _
                        " Score = '" & dtScore.Rows(i).Item("Score") & "', " & _
                        " recDt=getdate(), recUser='" & CommonFxn.User.ID & "' " & _
                        " Where pRowID = '" & Trim(dtScore.Rows(i).Item("pRowID")) & "' "

                    If CommonFxn.ExecuteQuery(strQry) < 0 Then
                        ErrorCode2Msg("Could not update Item List ")
                        Return False
                    End If
                End If
            Next
            Return True
        End Function

        Private Function GetRatingList() As Boolean
            Dim i As Integer
            Dim strTemp, arrTemp(), arrVal() As String
            Dim dr(), Ndr As DataRow
            Dim blnDirty As Boolean

            strTemp = Trim(Request("hdRating_Save"))
            If Trim(strTemp) = "" Then Return False

            arrTemp = Split(strTemp, "|~!")
            If IsNothing(arrTemp) Then Return False

            For i = 0 To arrTemp.Length - 1
                arrVal = Split(arrTemp(i), "!~|")
                dr = dtScore.Select("pRowID = '" & Trim(arrVal(0)) & "' And pRowID <> ''")
                If dr.Length < 1 Then
                    Ndr = dtScore.NewRow()
                    Ndr("pRowID") = Trim(arrVal(0))
                    Ndr("VendorID") = Trim(arrVal(1))
                    Ndr("ParameterID") = Trim(arrVal(2))
                    Ndr("Score") = Val(arrVal(3))
                    dtScore.Rows.Add(Ndr)
                    blnDirty = True
                Else
                    dr(0).Item("VendorID") = Trim(arrVal(1))
                    dr(0).Item("ParameterID") = Trim(arrVal(2))
                    dr(0).Item("Score") = Val(arrVal(3))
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
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/BuyerEaseBH.VendorRatingEntryV2,BuyerEaseBH.ashx'></script>" & vbNewLine)
            ' ----------------------------------------------------------

            ' ---- Include Script Files --------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("ProductJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/ProductJS.js")
            Page.ClientScript.RegisterClientScriptInclude("JavaScriptsJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/JavaScripts.js")
            '' ----------------------------------------------------------------------

            '' ---- Initiate JS -----------------------------------------------------
            sbScript.Append(" <script type='text/javascript' language='javascript'> " & vbNewLine)
            sbScript.Append("InitJS('VENDORRATINGENTRYV2', VendorRatingEntryV2, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)
            '' ---------------------------------------------------------------------

            '' ---- C1 Calendar -----------------------------------------------------
            sbScript.Append(FrontObject.GetC1DateClientSideScript(c1DatePickerControl.ClientID))
            '' ----------------------------------------------------------------------          

            '' ---- Call Submit -----------------------------------------------------
            sbScript.Append(" function callsubmit() { " & vbNewLine)
            sbScript.Append("   if(GetObjectByID('hdpRowID') == null) return false;" & vbNewLine)
            sbScript.Append("   var str='', i; " & vbNewLine)

            sbScript.Append("   if(!RatingList_Save()) return false; " & vbNewLine)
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