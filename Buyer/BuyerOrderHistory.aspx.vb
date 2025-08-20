
Namespace BuyerEaseBH

    Partial Class BuyerOrderHistory
        Inherits System.Web.UI.Page
        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon
        Public ds As DataSet
        Public dt_HistoryHdr, dt_HistoryDtl As DataTable
        Private strRedirectUrl As String
        Public cmpID As String
        Public sQuery, strWebPath As String
        Public blnItemPrice As Boolean
        Public intTotalPages, intSelectedPage, intPageSize As Integer

#Region " Web Form Designer Generated Code "
        <System.Diagnostics.DebuggerStepThrough()> Private Sub InitializeComponent()
        End Sub
        Private Sub Page_PreInit(ByVal sender As Object, ByVal e As EventArgs) Handles Me.PreInit
          
        End Sub
        Private Sub Page_Init(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles MyBase.Init

        End Sub
#End Region

#Region " Page Load "
        Private Sub Page_Load(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles MyBase.Load
            Ajax.Utility.RegisterTypeForAjax(GetType(BuyerOrderHistory))
            cmpID = Session("cmmName")
            CommonFxn = Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            ' ----- Work on Paging ---------------------------------------------
            intSelectedPage = Val(Request("hdSelectedPage"))
            intPageSize = Val(Request("hdPageSize"))
            If intPageSize < 1 Then intPageSize = 10
            ' ------------------------------------------------------------------
            If (Not CommonFxn.Buyer.LoggedIn) Then
                strWebPath = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)
                'Response.Redirect(strWebPath & "/Buyer/BuyerLogin.aspx?redirectUrl=" & strWebPath & "/Buyer/BuyerOrderHistory.aspx")
            End If

            If LoadData() Then
                Exit Sub
            End If

            Me.Title = "Welcome to " & Trim(CommonFxn.SystemValues.Item("ProductName")) & " - a Tool to simplify buying process"
        End Sub

        Private Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles MyBase.PreRender
            BuildClientSideScript()
        End Sub

#End Region

#Region "Load Data"
        Private Function LoadData() As Boolean
            sQuery = "Select Row_Number() Over (Order by RequestDate Desc) As RowNumber,"
            sQuery &= "pRowID,UserID,IsRequestSent,RequestDate "
            sQuery &= "from CartHdr "
            sQuery &= "  Where UserID='" & CommonFxn.Buyer.BuyerID & "'  "

            sQuery = " WITH ROW_TABLE AS (" & sQuery & ") SELECT *, (SELECT COUNT(*) FROM ROW_TABLE) As TotalRecords   FROM ROW_TABLE "
            sQuery &= "   WHERE RowNumber > " & (intSelectedPage * intPageSize) & " "
            sQuery &= "       AND RowNumber <= " & ((intSelectedPage + 1) * intPageSize) & " "
            sQuery &= "   ORDER BY RowNumber  "

            sQuery &= "          " & Chr(253) & "            "
            sQuery &= "Select "
            sQuery &= " Cart.CartHdrID,Cart.ItemID,Isnull(Cart.Qty,0) As Qty,Isnull(Cart.ItemPrice,0) As ItemPrice, "
            sQuery &= "Isnull(Itm.ImageName,'') as ImageName, Isnull(Itm.ItemDescr,'') As ItemDescr, "
            sQuery &= " ItemCode = (CASE WHEN lTrim(rTrim(ISNULL(Itm.IntroCode,''))) <> '' THEN lTrim(rTrim(ISNULL(Itm.IntroCode,''))) ELSE dbo.RemoveZero(Itm.ItemNo,2) END) "
            sQuery &= " from CartItemDtl Cart "
            sQuery &= " Left Join ItemMst Itm on  Itm.pRowID=Cart.ItemID "
            sQuery &= "  Where CartHdrID In  "
            sQuery &= " (Select pRowID from CartHdr Where UserID='" & CommonFxn.Buyer.BuyerID & "')  "
            ds = CommonFxn.GetData(sQuery)



            If IsNothing(ds) Then Return False
            If ds.Tables.Count < 2 Then Return False
            dt_HistoryHdr = ds.Tables(0)
            dt_HistoryDtl = ds.Tables(1)

            ' --- Compute Total Number of Pages Start----------------------By Deepak 01 Oct,14
            Dim intRemainder As Integer
            intRemainder = 0 : intTotalPages = 1
            If dt_HistoryHdr.Rows.Count > 0 Then intTotalPages = Val(dt_HistoryHdr.Rows(0)("TotalRecords"))
            intTotalPages = System.Math.DivRem(intTotalPages, intPageSize, intRemainder)
            If intRemainder > 0 Then intTotalPages += 1
            intSelectedPage = System.Math.Max(0, System.Math.Min(intSelectedPage, intTotalPages - 1))
            ' --- Compute Total Number of Pages Start----------------------By Deepak 01 Oct,14

            Return True
        End Function
#End Region

#Region "Button Event"
        Protected Sub btnGo_Click(ByVal sender As Object, ByVal e As System.EventArgs)
            LoadData()
        End Sub
#End Region

#Region "HTML Data"
        Public Sub HTMLData()
            Dim sImgName, sHdr_ID, strImageFile, strItemID As String
            Dim dr() As DataRow
            blnItemPrice = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~09~15")) > 0
            If IsNothing(dt_HistoryHdr) Then
                Response.Write("<tr class='BG1' style='height:24px'>")
                Response.Write("<td class='LBorder TBorder HeadingTxt1 Bold' valign='middle' align='center' colspan='8'>")
                Response.Write("No Record  Found!")
                Response.Write("</td>")
                Response.Write("</tr>")
                Exit Sub
            End If
            If dt_HistoryHdr.Rows.Count < 1 Then
                Response.Write("<tr class='BG1' style='height:24px'>")
                Response.Write("<td class='LBorder TBorder HeadingTxt1 Bold' valign='middle' align='center' colspan='8'>")
                Response.Write("No Record  Found!")
                Response.Write("</td>")
                Response.Write("</tr>")
                Exit Sub
            End If


                Response.Write("<tr class='BG1' style='height:24px'>")

                Response.Write("<td class='LBorder TBorder HeadingTxt1 Bold' valign='middle' align='center' style='width:5%;'>")
                Response.Write("S.No.")
                Response.Write("</td>")

            Response.Write("<td class='LBorder TBorder HeadingTxt1 Bold' valign='middle' align='center' style='width:8%;'>")
                Response.Write("Request No")
                Response.Write("</td>")

            Response.Write("<td class='LBorder TBorder HeadingTxt1 Bold' valign='middle' align='center' style='width:8%;'>")
            Response.Write("Request Status")
            Response.Write("</td>")


            Response.Write("<td class='LBorder TBorder HeadingTxt1 Bold' valign='middle' align='center' style='width:15%;'>")
                Response.Write("Request Date")
                Response.Write("</td>")


            Response.Write("<td colspan='5' class='LBorder TBorder RBorder HeadingTxt1 Bold' valign='middle' align='center' style='width:64%;'>")
                Response.Write("Item Descripation")
                Response.Write("</td>")


                Response.Write("</tr>")
            Response.Write("<tr class='BG1' style='height:24px'><td class='LBorder'></td><td class='LBorder'></td><td class='LBorder'></td><td class='LBorder'></td>")

            Response.Write("<td class='LBorder TBorder HeadingTxt1 Bold' valign='middle' align='center' colspan='2'>")
                Response.Write("Item")
            Response.Write("</td>")
           
            Response.Write("<td class='LBorder TBorder HeadingTxt1 Bold' valign='middle' align='center' >")
            Response.Write("Qty")
            Response.Write("</td>")

            If blnItemPrice Then
                Response.Write("<td class='LBorder TBorder HeadingTxt1 Bold' valign='middle' align='center'>")
                Response.Write("Price(Per Unit)")
                Response.Write("</td>")

                Response.Write("<td class='LBorder TBorder RBorder HeadingTxt1 Bold' valign='middle' align='center'>")
                Response.Write("Total Price")
                Response.Write("</td>")
            Else
                Response.Write("<td colspan='2' class='RBorder TBorder' valign='middle' align='center'>")
                Response.Write("</td>")
            End If

               

                Response.Write("</tr>")


                For I = 0 To dt_HistoryHdr.Rows.Count - 1
                    sHdr_ID = Trim(dt_HistoryHdr.Rows(I).Item("pRowID"))
                    Response.Write("<tr>")

                    Response.Write("<td valign='middle' align='center' class='LBorder TBorder Text2'  style='height:24px'>")
                Response.Write(Val(dt_HistoryHdr.Rows(I).Item("RowNumber")))
                    Response.Write("</td>")

                    Response.Write("<td valign='middle' align='center' class='LBorder TBorder Text2'>")
                    Response.Write(Trim(dt_HistoryHdr.Rows(I).Item("pRowID")))
                    Response.Write("</td>")

                Response.Write("<td valign='middle' align='center' class='LBorder TBorder Text2'>")
                If Val(dt_HistoryHdr.Rows(I).Item("IsRequestSent")) > 0 Then
                    Response.Write("<span style='color:green;font-weight: bold;'>Responded</span>")
                Else
                    Response.Write("<span style='color:red;font-weight: bold;'>Pending</span>")
                End If
                Response.Write("</td>")


                Response.Write("<td valign='middle' align='center' class='LBorder TBorder Text2' >")
                    Response.Write(Trim(dt_HistoryHdr.Rows(I).Item("RequestDate")))
                    Response.Write("</td>")

               



                dr = dt_HistoryDtl.Select("CartHdrID='" & sHdr_ID & "'")

                If dr.Length > 0 Then
                    For L = 0 To dr.Length - 1
                        sImgName = Trim(dr(L).Item("ImageName"))
                        strItemID = Trim(dr(L).Item("ItemID"))

                        If L > 0 Then
                            Response.Write("</tr><tr> <td class='LBorder'></td> <td class='LBorder'></td> <td class='LBorder'></td><td class='LBorder'></td>")
                        End If

                        If sImgName <> "" Then
                            strImageFile = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebCommunityRoot) & "images/CartView/" & sImgName
                        Else
                            strImageFile = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/NoImgIcon.png"
                        End If


                        'Item Image Part
                        Response.Write("<td align='center'  valign='middle' style='padding:3px;' class='LBorder TBorder Text2' width='10%' >")
                        Response.Write("<div class='BuyerItemImg'> <img id='imgItem_" & I & "' name ='imgItem_" & I & "' src='" & strImageFile & "' onclick=javascript:ShowItemMaster('" & strItemID & "'); style='cursor: pointer' alt='View Item' title='View Item' /></div>")
                        Response.Write("</td>")


                        'Item Detail part Start
                        Response.Write("<td  align='left' valign='top' style='padding-top:7px;'  class='TBorder Text2' >")
                        'Response.Write("<a class='AnchorDefault_4'  href=javascript:ShowItemMaster('" & strItemID & "'); ><div  class='more-less'> <div class='more-block'><p>" & FrontObject.FixJSText(Trim(dr(L).Item("ItemDescr"))) & "</p></div></div></a>")
                        Response.Write("<div class='ViewMoreTxt Text2'>" & Trim(dr(L).Item("ItemDescr")) & "</div>")
                        Response.Write("</td>")

                        Response.Write("<td  align='center' valign='middle'  class='LBorder TBorder Text2' width='10%' >")
                        Response.Write(Val(dr(L).Item("Qty")))
                        Response.Write("</td>")

                        If blnItemPrice Then
                            Response.Write("<td  align='center' valign='middle'  class='LBorder TBorder Text2'  width='10%'>")
                            Response.Write(Val(dr(L).Item("ItemPrice")))
                            Response.Write("</td>")

                            Response.Write("<td  align='center' valign='middle'  class='LBorder TBorder RBorder Text2'  width='10%'>")
                            Response.Write(Val(Val(dr(L).Item("ItemPrice")) * Val(dr(L).Item("Qty"))))
                            Response.Write("</td>")
                        Else
                            Response.Write("<td colspan='2' class='RBorder TBorder' valign='middle' align='center'>")
                            Response.Write("</td>")
                        End If
                        'Item Detail part Start
                    Next



                Else
                    Response.Write("<td class='LBorder TBorder'></td> <td class='TBorder'></td> <td class='LBorder TBorder'></td> " & IIf(blnItemPrice, "<td class='LBorder TBorder'></td> <td class='LBorder TBorder RBorder'></td>", "<td class='TBorder RBorder' colspan='2'></td>") & " ")
                End If

                Response.Write("</tr>")
            Next
                Response.Write("<tr>")
            Response.Write("<td colspan='9' class='BBorder RBorder'></td>")
                Response.Write("</tr>")

        End Sub
#End Region

#Region " Client Side Script "
        Protected Sub BuildClientSideScript()
            Dim sbScript As System.Text.StringBuilder
            sbScript = New System.Text.StringBuilder

            ' ----- Register AJAX --------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/common.ashx'></script>" & vbNewLine)
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/BuyerEaseBH.BuyerOrderHistory,BuyerEaseBH.ashx'></script>" & vbNewLine)
            ' ----------------------------------------------------------

            ' ---- Include Script Files --------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("HomePageJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/HomePageJS.js")
            Page.ClientScript.RegisterClientScriptInclude("ProductJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/ProductJS.js")
            Page.ClientScript.RegisterClientScriptInclude("JavaScriptsJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/JavaScripts.js")
            ' ----------------------------------------------------------------------

            ' ---- Initiate JS -----------------------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript'> " & vbNewLine)
            ' ----------------------------------------------------------------------            
            sbScript.Append(" InitJS('BUYERORDERHISTORY', BuyerOrderHistory, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "', '" & cmpID & "');" & vbNewLine)
            ' ---- Page Load -------------------------------------------------------
            sbScript.Append(" function pload(StatusMsg) { " & vbNewLine)

            sbScript.Append("}" & vbNewLine)
            '' ----------------------------------------------------------------------

            ' ---- Show Item Master ------------------------------------------------
            sbScript.Append(" function ShowItemMaster(jRowID){ " & vbNewLine)
            If CommonFxn.User.LoggedIn And CommonFxn.GetOption("301061000") Then
                sbScript.Append("   jsCallMasterForm('ITEM',jRowID);" & vbNewLine)
            Else : sbScript.Append("   jsCallMasterForm('PRESALES_ITEM_DETAIL',jRowID);" & vbNewLine)
            End If
            sbScript.Append("  }" & vbNewLine)
            ' ----------------------------------------------------------------------


            sbScript.Append(" </script> " & vbNewLine)

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)

        End Sub
#End Region
    End Class
End Namespace


