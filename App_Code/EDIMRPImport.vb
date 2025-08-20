' ---------Added By :-Vinay Rai ----------
'  --------- Date :- 08-Dec-2015 ----------
'   ----------- Reasion :- EDI MRP ---------
#Region "Name Space"
Imports Microsoft.VisualBasic
Imports System.Drawing
Imports DocumentFormat.OpenXml.Packaging
Imports DocumentFormat.OpenXml
Imports System.Collections.Generic
Imports System.Linq
Imports System.Data
#End Region

Public Class EDIMRPImport

#Region "Global variable"
    Private dtMrpHDr, dtMaterial, dtActivity, dtOverHead As DataTable
    Private ds, dsErroLog As DataSet
    Private strErrorMessage, strBusinessPKName, strQry, strErrorFilepRowID As String
    Private CommonFxn As CommonLayer.Common
    Private FrontObject As BuyerEaseBH.FrontCommon
    Private DateFormat As Int16
#End Region

#Region " Class level constructor  "
    Public Sub New(ByVal objCommon As CommonLayer.Common)
        CommonFxn = objCommon
        FrontObject = New BuyerEaseBH.FrontCommon(CommonFxn)

        DateFormat = IIf(CommonFxn.User.UserPreferences.Item("DateFormat") = 2, 2, 1)
        ErrorMessage = ""
    End Sub
#End Region

#Region "Import Excel File"
#Region "ErrorMessage property"
    Public Property ErrorMessage() As String
        Get
            ErrorMessage = strErrorMessage
        End Get
        Set(ByVal value As String)
            strErrorMessage = value
        End Set
    End Property
#End Region
#Region "Excel Oledb Connection"
    Public Function ImportExcelViaOleDB(ByVal strFileName As String, ByVal strpRowID As String, Optional ByVal iWorkType As Int16 = 0) As Boolean
        If Trim(strFileName) = "" Then Return True
        Dim dtExlObj As DataTable
        strErrorFilepRowID = strpRowID
        Dim ExlObj As New ExcelObject(strFileName)
        Try
            dtExlObj = ExlObj.GetSchema()
            For Each DrExl As DataRow In dtExlObj.Rows
                If InStr("__" & LCase(Trim(DrExl("TABLE_NAME"))) & "__", "_xlnm#_filterdatabase") > 0 OrElse InStr("__" & LCase(Trim(DrExl("TABLE_NAME"))) & "__", "print_area") > 0 Then Continue For
                Select Case Trim(DrExl("TABLE_NAME").ToString())
                    Case "MRP$"
                        dtMrpHDr = ExlObj.ReadTable(Trim(DrExl("TABLE_NAME")))
                    Case "Material$"
                        dtMaterial = ExlObj.ReadTable(Trim(DrExl("TABLE_NAME")))
                    Case "Activity$"
                        dtActivity = ExlObj.ReadTable(Trim(DrExl("TABLE_NAME")))
                    Case "OverHead$"
                        dtOverHead = ExlObj.ReadTable(Trim(DrExl("TABLE_NAME")))
                    Case Else
                End Select
            Next
            If IsNothing(dtMrpHDr) Or IsNothing(dtMaterial) Or IsNothing(dtActivity) Or IsNothing(dtOverHead) Then
                ErrorMessage = " Invalid File!"
                Return False
            End If
            ExlObj.CloseConnection()
            dtExlObj = Nothing : ExlObj = Nothing
        Catch
            ErrorMessage = " ERROR while reading Data "
            ExlObj.CloseConnection()
            Return False
        End Try
        dtMrpHDr.Columns.Add("ErrorMsg", GetType(String))
        dtMaterial.Columns.Add("ErrorMsg", GetType(String))
        dtActivity.Columns.Add("ErrorMsg", GetType(String))
        dtOverHead.Columns.Add("ErrorMsg", GetType(String))
        ValidateMrp()
        dsErroLog = New DataSet()
        dsErroLog.Tables.Add(dtMrpHDr.Copy())
        dsErroLog.Tables.Add(dtMaterial.Copy())
        dsErroLog.Tables.Add(dtActivity.Copy())
        dsErroLog.Tables.Add(dtOverHead.Copy())
        ExportToExcel(dsErroLog)
        For i = 0 To dtMrpHDr.Rows.Count - 1
            '================================Save MRP HDR===================================
            If CommonFxn.ExecuteQuery("begin tran") < 0 Then
                ErrorMessage = "Could not connect to Database, Contact Administrator!!!"
                Return False
            End If
            If IsDBNull(dtMrpHDr.Rows(i).Item("BuyerPONo")) Then Continue For
            If Trim(dtMrpHDr.Rows(i).Item("BuyerPONo")) = "" Then Continue For
            If Not SavePoMrpHdr(i, strpRowID) Then
                CommonFxn.ExecuteQuery("RollBack Tran")
                ''Return False
            Else
                CommonFxn.ExecuteQuery("commit tran")
            End If

            '===============================================================================
        Next
       
       
        Return True
    End Function
#End Region
#Region "Save POMrpHdr"
    Public Function SavePoMrpHdr(ByVal i As Integer, ByVal strFilepRowID As String) As Boolean
        Dim dsColor As DataSet
        Dim HdrcolorID, HdrColor As String
        HdrcolorID = ""
        If Not IsDBNull(dtMrpHDr.Rows(i).Item("Color")) Then HdrColor = dtMrpHDr.Rows(i).Item("Color")
        strQry = " Select PGenRowID as ColorID from genMst where GenID='010' and Upper(ltrim(rtrim(MainDescr)))=Upper('" & Trim(HdrColor) & "')"
        dsColor = CommonFxn.GetData(strQry)
        If IsNothing(dsColor) Then HdrcolorID = ""
        If dsColor.Tables(0).Rows.Count > 0 Then HdrcolorID = dsColor.Tables(0).Rows(0).Item("ColorID")
        If IsDBNull(dtMrpHDr.Rows(i).Item("BuyerPONo")) Then Return False
        If Trim(dtMrpHDr.Rows(i).Item("BuyerPONo")) = "" Then Return False
        If IsDBNull(dtMrpHDr.Rows(i).Item("Item_Code")) Then
            ErrorMessage = " Item Code can not be blank!"
            Return False
        ElseIf Trim(dtMrpHDr.Rows(i).Item("Item_Code")) = "" Then
            ErrorMessage = " Item Code can not be blank!"
            Return False
        End If
        Dim strItemUnit As String = ""
        Dim strMrpHdrID As String = ""
        strQry = " Select pIDtl.pRowID as ItemDtlID,iMst.pRowID as ItemID,Isnull(iMst.UnitID,'') as UnitID,Isnull(pIDtl.OrderQty,0) as ItemQty from PoHdr pHdr " & _
                 " Inner JOin PoItemHdr pIHdr on pIHdr.POID=pHdr.pRowID  " & _
                 " Inner Join POItemDtl pIDtl on pIDtl.poItemHdrID=pIHdr.pRowID " & _
                 " Inner Join ItemMst iMst on iMst.pRowID=pIDtl.ItemID " & _
                 " where Upper(ltrim(rtrim(pHdr.BuyerPONo)))='" & UCase(Trim(dtMrpHDr.Rows(i).Item("BuyerPONo"))) & "' and (Upper(Left(rTrim(lTrim(iMst.ItemNo)), 2)+''+Convert(Varchar,Convert(Int,right(rTrim(lTrim(iMst.ItemNo)),8))))='" & UCase(Trim(dtMrpHDr.Rows(i).Item("Item_Code"))) & "' Or Upper(Ltrim(rtrim(CustomerItemRef)))='" & UCase(Trim(dtMrpHDr.Rows(i).Item("Item_Code"))) & "')  and pHdr.PoType in ('21','26') " & IIf(Trim(HdrcolorID) = "", "", " and pIDtl.ColorID='" & Trim(HdrcolorID) & "'") & " " & _
                 " " & Chr(253) & " " & _
                 " Select pGenRowID as pItemUnit from GenMst where GenID='050' and (Upper(Ltrim(rTrim(Isnull(MainDescr,''))))=Upper('" & Trim(dtMrpHDr.Rows(i).Item("Unit")) & "') OR  Upper(lTrim(rTrim(Isnull(Abbrv,''))))=Upper('" & Trim(dtMrpHDr.Rows(i).Item("Unit")) & "')) "
        ds = CommonFxn.GetData(strQry)
        If IsNothing(ds) Then Return False
        If ds.Tables(0).Rows.Count < 1 Then
            'dtMrpHDr.Rows(i).Item("ErrorMsg") = "  BuyerPONo or Item Code not found in buyerease data base "
            ErrorMessage = " Invalid BuyerPONo or Item Code!!"
            Return False
        End If
        strQry = " Select pRowID MrpHdrID from POMrpHDr where PoItemDtlID='" & ds.Tables(0).Rows(0).Item("ItemDtlID") & "' "
        Dim dsMrp As DataSet = CommonFxn.GetData(strQry)
        If IsNothing(dsMrp) Then
        ElseIf dsMrp.Tables(0).Rows.Count > 1 Then
            strMrpHdrID = Trim(dsMrp.Tables(0).Rows(0).Item("MrpHdrID"))
        End If
        If ds.Tables(1).Rows.Count < 1 Then
            strItemUnit = Trim(ds.Tables(0).Rows(0).Item("UnitID"))
        Else
            strItemUnit = Trim(ds.Tables(1).Rows(0).Item("pItemUnit"))
        End If
        Dim strEDIPoMRPHdrID As String = CommonFxn.GenerateNewID("EDIPOMRPHdr")
        Dim dblQty As Double = 0
        If Not IsDBNull(dtMrpHDr.Rows(i).Item("QTY")) Then dblQty = Val(Trim(dtMrpHDr.Rows(i).Item("QTY")))
        Dim dblrate As Double = 0
        If Not IsDBNull(dtMrpHDr.Rows(i).Item("Overage_Qty_Per")) Then dblrate = Val(dtMrpHDr.Rows(i).Item("Overage_Qty_Per"))
        Dim OverageValue As Double = Val(dblQty) + (Val(dblQty) * Val(dblrate) / 100)
        Dim dblProfitability_Conv_Rate As Double = 0
        If Not IsDBNull(dtMrpHDr.Rows(i).Item("Profitability_Conv_Rate")) Then dblProfitability_Conv_Rate = Val(dtMrpHDr.Rows(i).Item("Profitability_Conv_Rate"))
        strQry = " Insert into EDIPOMRPHdr (pRowID, LocID, POItemDtlID,ItemQty,OveragePer,OverageQty,Remarks,Status, " & _
                         " recDirty, recEnable, recUser, recDt,recAddUser,recAddDt,ItemUnit,POItemQty,POItemUnit,UnitConversionExit,ProfitabilityConvRate,EDIFileName,MRPID) " & _
                         " Values ( '" & strEDIPoMRPHdrID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "','" & ds.Tables(0).Rows(0).Item("ItemDtlID") & "'," & Val(dtMrpHDr.Rows(i).Item("QTY")) & ", " & _
                         " " & Val(dtMrpHDr.Rows(i).Item("Overage_Qty_Per")) & "," & Val(OverageValue) & ", '','00',1,1,'" & CommonFxn.User.ID & "',getdate()," & _
                         " '" & CommonFxn.User.ID & "',getdate(),'" & Trim(ds.Tables(0).Rows(0).Item("UnitID")) & "'," & Trim(ds.Tables(0).Rows(0).Item("ItemQty")) & "," & _
                         " '" & Trim(strItemUnit) & "',0," & Val(dblProfitability_Conv_Rate) & ",'" & strFilepRowID & "','" & strMrpHdrID & "')"
        If CommonFxn.ExecuteQuery(strQry) < 0 Then Return False
        If Not SaveMRPCostsheet(dtMrpHDr.Rows(i).Item("SNo"), strEDIPoMRPHdrID, OverageValue) Then Return False
        Return True
    End Function
#End Region
#Region "Save Mrp CostSheet"
    Public Function SaveMRPCostsheet(ByVal strMRPNO As String, ByVal strpRowMrpID As String, Optional ByVal dblOverAgeValue As Double = 0) As Boolean
        Dim strColorID, strCUnitID As String
        Dim strMatCode As String = ""
        Dim strProActivity As String = ""
        Dim dvMaterial As DataView = New DataView(dtMaterial)
        dvMaterial.RowFilter = "MRPNO='" & Trim(strMRPNO) & "'"
        'dvMaterial.Sort = " Material_Code Desc"
        For i = 0 To dvMaterial.Count - 1
            If IsDBNull(dvMaterial(i).Item("Material_Code")) Then Continue For
            If Trim(dvMaterial(i).Item("Material_Code")) = "" Then Continue For
            If IsDBNull(dvMaterial(i).Item("Material_type")) Then
                'If drMrp.Length > 0 Then drMrp(0)("ErrorMsg") = " Invalid Material Type"
                ErrorMessage = " Invalid Material Type!"
                Return False
            End If
            If InStr("__02__11__12__71__", "_" & Format(Val(dvMaterial(i).Item("Material_type")), "00") & "_") < 1 Then
                'If drMrp.Length > 0 Then drMrp(0)("ErrorMsg") = " Invalid Material Type"
                ErrorMessage = " Invalid Material Type!"
                Return False
            End If
            Dim dblConsumtion As Double
            Dim strItemCSRowID As String
            If strMatCode <> UCase(Trim(dvMaterial(i).Item("Material_Code"))) Then
                strMatCode = UCase(Trim(dvMaterial(i).Item("Material_Code")))
                strQry = " Select pRowID as MaterialID from  vwMaterialMst where (Upper(left(ItemNo,2)+''+Convert(Varchar,Convert(Int,right(ItemNo,8))))=Upper('" & Trim(dvMaterial(i).Item("Material_Code")) & "') Or Upper(Ltrim(rtrim(Isnull(ItemDescr,''))))=ltrim(rtrim(Upper('" & Trim(dvMaterial(i).Item("Material_Code")) & "')))) and ItemTypeID='" & Trim(Format(Val(dvMaterial(i).Item("Material_type")), "00")) & "' " & _
                         " " & Chr(253) & " " & _
                        " Select PGenRowID as ColorID from genMst where GenID='010' and Upper(ltrim(rtrim(MainDescr)))=Upper('" & Trim(IIf(IsDBNull(dvMaterial(i).Item("Color")), "", dvMaterial(i).Item("Color"))) & "') " & _
                        " " & Chr(253) & " " & _
                        " Select PGenRowID as CUnitID  from genMst where GenID='050' and Upper(ltrim(rtrim(MainDescr)))=Upper('" & Trim(IIf(IsDBNull(dvMaterial(i).Item("Unit")), "", dvMaterial(i).Item("Unit"))) & "') "
                ds = CommonFxn.GetData(strQry)
                If IsNothing(ds) Then
                    ErrorMessage = "Invalid material Code!!"
                    Return False
                ElseIf ds.Tables(0).Rows.Count < 1 Then
                    ErrorMessage = "Invalid material Code!!"
                    Return False
                End If
                If ds.Tables(1).Rows.Count > 0 Then
                    strColorID = ds.Tables(1).Rows(0).Item("ColorID")
                Else
                    strColorID = ""
                End If
                If ds.Tables(2).Rows.Count > 0 Then
                    strCUnitID = ds.Tables(2).Rows(0).Item("CUnitID")
                Else
                    strCUnitID = ""
                End If
                strItemCSRowID = CommonFxn.GenerateNewID("EDIPOMRPCostSheet")
                dblConsumtion = Val(IIf(IsDBNull(dvMaterial(i).Item("Consumption")), 0, dvMaterial(i).Item("Consumption"))) + (Val(IIf(IsDBNull(dvMaterial(i).Item("Consumption")), 0, dvMaterial(i).Item("Consumption")) * Val(IIf(IsDBNull(dvMaterial(i).Item("Wastage")), 0, dvMaterial(i).Item("Wastage")))) / 100)
                strQry = "Insert into EDIPOMRPCostSheet (pRowID, LocID, POMRPHdrID, ComponentType, SeqNo, " & _
                    " MaterialID,RMaterialID, ComponentID, ColorID, MaterialWidth, AddOnInfo, ComponentFormula, " & _
                    " ComponentValueModified, Rate, BaseConsumption, WastePage, Consumption, ComponentValue, numVal1, numVal2, numVal3, " & _
                    " PackType, CalFormulaID, CalFormulaL, CalFormulaW, CalFormulaH, CalFormulaNo, Weight,Buy,PackingMatCalType,PackingMatCalValue,TotalConsumptionQty,TotalRMaterialQty,ItemOQty,VendorID,CUnitID, " & _
                    " recDirty, recEnable, recAddUser, recAddDt, recUser, recDt) " & _
                    " Values ( '" & strItemCSRowID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                    " '" & strpRowMrpID & "',1, " & _
                    " " & i + 1 & ", " & _
                    " '" & Trim(ds.Tables(0).Rows(0).Item("MaterialID")) & "',null,null, " & _
                    " " & IIf(strColorID <> "", "'" & Trim(strColorID) & "'", "null") & ", " & _
                    " " & Val(IIf(IsDBNull(dvMaterial(i).Item("Width")), 0, dvMaterial(i).Item("Width"))) & ", " & _
                    " '" & Replace(Trim(IIf(IsDBNull(dvMaterial(i).Item("Add_On_Info")), "", dvMaterial(i).Item("Add_On_Info"))), "'", "''") & "', " & _
                    " " & Val(IIf(IsDBNull(dvMaterial(i).Item("Calculation_Type")), 0, dvMaterial(i).Item("Calculation_Type"))) & ", " & _
                    " " & Val(IIf(IsDBNull(dvMaterial(i).Item("Calculation_Value")), 0, dvMaterial(i).Item("Calculation_Value"))) & ", " & _
                    " " & Val(IIf(IsDBNull(dvMaterial(i).Item("Rate")), 0, dvMaterial(i).Item("Rate"))) & "," & Val(IIf(IsDBNull(dvMaterial(i).Item("Consumption")), 0, dvMaterial(i).Item("Consumption"))) & ", " & _
                    " " & Val(IIf(IsDBNull(dvMaterial(i).Item("Wastage")), 0, dvMaterial(i).Item("Wastage"))) & ", " & _
                    " " & dblConsumtion & "," & Val(dblConsumtion) * dblOverAgeValue * Val(IIf(IsDBNull(dvMaterial(i).Item("Rate")), 0, dvMaterial(i).Item("Rate"))) & ",0,0,0, " & _
                    " " & Val(IIf(IsDBNull(dvMaterial(i).Item("Pack_Type")), 0, dvMaterial(i).Item("Pack_Type"))) & ", " & _
                    " null , " & _
                    " " & Val(IIf(IsDBNull(dvMaterial(i).Item("Formula_Length")), 0, dvMaterial(i).Item("Formula_Length"))) & ", " & _
                    " " & Val(IIf(IsDBNull(dvMaterial(i).Item("Formula_Width")), 0, dvMaterial(i).Item("Formula_Width"))) & ", " & _
                    " " & Val(IIf(IsDBNull(dvMaterial(i).Item("Formula_Height")), 0, dvMaterial(i).Item("Formula_Height"))) & ", " & _
                    " " & Val(IIf(IsDBNull(dvMaterial(i).Item("Calculation_No")), 0, dvMaterial(i).Item("Calculation_No"))) & ", " & _
                    " " & Val(IIf(IsDBNull(dvMaterial(i).Item("Weight")), 0, dvMaterial(i).Item("Weight"))) & ", " & _
                    " " & Val(IIf(IsDBNull(dvMaterial(i).Item("Buy_Make")), 0, dvMaterial(i).Item("Buy_Make"))) & ", " & _
                    " 0, 0, " & _
                    " " & Val(dblConsumtion) * dblOverAgeValue & ", " & _
                    " 0,0, " & _
                    " null," & IIf(strCUnitID <> "", "'" & Trim(strCUnitID) & "'", "null") & ", " & _
                    " 1, 1,'" & CommonFxn.User.ID & "', getdate(), '" & CommonFxn.User.ID & "', getdate() ) "
                If CommonFxn.ExecuteQuery(strQry) < 0 Then
                    ErrorMessage = "MRP Material Detail could not Insert!"
                    Return False
                End If
            End If
            '==========================Save RawMaterial and Process==================================================================
            If IsDBNull(dvMaterial(i).Item("RMMaterial")) Then Continue For
            If IsDBNull(dvMaterial(i).Item("Buy_Make")) Then Continue For
            If Val(dvMaterial(i).Item("Buy_Make")) = 0 Then Continue For
            Dim strRMMaterial As String = IIf(IsDBNull(dvMaterial(i).Item("RMMaterial")), "", Trim(dvMaterial(i).Item("RMMaterial")))
            Dim dblRM_Width As Double = Val(IIf(IsDBNull(dvMaterial(i).Item("RM_Width")), 0, Trim(dvMaterial(i).Item("RM_Width"))))
            Dim dblRM_QTY As Double = Val(IIf(IsDBNull(dvMaterial(i).Item("RM_QTY")), 0, Trim(dvMaterial(i).Item("RM_QTY"))))
            Dim dblQTY As Double = Val(dblConsumtion) * dblOverAgeValue * Val(IIf(IsDBNull(dvMaterial(i).Item("RM_QTY")), 0, Trim(dvMaterial(i).Item("RM_QTY"))))
            Dim dblRM_Rate As Double = Val(IIf(IsDBNull(dvMaterial(i).Item("RM_Rate")), 0, Trim(dvMaterial(i).Item("RM_Rate"))))
            Dim dblTotalAmt As Double = Val(dblQTY * Val(IIf(IsDBNull(dvMaterial(i).Item("RM_Rate")), 0, Trim(dvMaterial(i).Item("RM_Rate")))))
            Dim strRM_Unit As String = IIf(IsDBNull(dvMaterial(i).Item("RM_Unit")), "", Trim(dvMaterial(i).Item("RM_Unit")))
            Dim strProcess_Name As String = IIf(IsDBNull(dvMaterial(i).Item("Process_Name")), "", Trim(dvMaterial(i).Item("Process_Name")))
            Dim dblWastage As Double = Val(IIf(IsDBNull(dvMaterial(i).Item("Wastage_Per")), 0, Trim(dvMaterial(i).Item("Wastage_Per"))))
            Dim dblProcess_Rate As Double = Val(IIf(IsDBNull(dvMaterial(i).Item("Process_Rate")), 0, Trim(dvMaterial(i).Item("Process_Rate"))))
            If Not SaveRawMaterial(strItemCSRowID, strRMMaterial, strColorID, dblRM_Width, dblRM_QTY, dblQTY, dblRM_Rate, _
                                   dblTotalAmt, strRM_Unit, strProcess_Name, dblWastage, dblProcess_Rate) Then
                Return False
            End If
            '==========================================================================================================================

        Next
        Dim dvActivity As DataView = New DataView(dtActivity)
        dvActivity.RowFilter = "MRPNO='" & Trim(strMRPNO) & "'"
        Dim strActivityCSRowID As String = ""
        For j = 0 To dvActivity.Count - 1
            If IsDBNull(dvActivity(j).Item("Activity")) Then Continue For
            If Trim(dvActivity(j).Item("Activity")) = "" Then Continue For
            If Trim(strProActivity) <> UCase(Trim(IIf(IsDBNull(dvActivity(j).Item("Activity")), "", dvActivity(j).Item("Activity")))) Then
                strProActivity = UCase(Trim(IIf(IsDBNull(dvActivity(j).Item("Activity")), "", dvActivity(j).Item("Activity"))))
                strQry = " Select pGenRowID as activtyID from GenMst where GenID='045' and  Upper(Ltrim(rtrim(Isnull(MainDescr,''))))=Upper('" & Trim(IIf(IsDBNull(dvActivity(j).Item("Activity")), "", dvActivity(j).Item("Activity"))) & "') "
                ds = CommonFxn.GetData(strQry)
                If IsNothing(ds) Then
                    ErrorMessage = "Invalid Activity!!"
                    Return False
                ElseIf ds.Tables(0).Rows.Count < 1 Then
                    ErrorMessage = "Invalid Activity!!"
                    Return False
                End If
                strActivityCSRowID = CommonFxn.GenerateNewID("EDIPOMRPCostSheet")
                Dim dblConsumtion As Double = 0
                strQry = "Insert into EDIPOMRPCostSheet (pRowID, LocID, POMRPHdrID, ComponentType, SeqNo, " & _
                    " MaterialID,RMaterialID, ComponentID, ColorID, MaterialWidth, AddOnInfo, ComponentFormula, " & _
                    " ComponentValueModified, Rate, BaseConsumption, WastePage, Consumption, ComponentValue, numVal1, numVal2, numVal3, " & _
                    " PackType, CalFormulaID, CalFormulaL, CalFormulaW, CalFormulaH, CalFormulaNo, Weight,Buy,PackingMatCalType,PackingMatCalValue,TotalConsumptionQty,TotalRMaterialQty,ItemOQty,VendorID,CUnitID, " & _
                    " recDirty, recEnable, recAddUser, recAddDt, recUser, recDt) " & _
                    " Values ( '" & strActivityCSRowID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                    " '" & strpRowMrpID & "',2, " & _
                    " " & j + 1 & ", " & _
                    " null,null,'" & ds.Tables(0).Rows(0).Item("activtyID") & "',null,0, '', " & _
                    " 0,0," & Val(IIf(IsDBNull(dvActivity(j).Item("Rate")), 0, dvActivity(j).Item("Rate"))) & ",0,0, " & _
                    " " & dblConsumtion & ",0," & Val(IIf(IsDBNull(dvActivity(j).Item("Capacity")), 0, dvActivity(j).Item("Capacity"))) & ",0,0,0, " & _
                    " null ,0,0,0,0,0,0, " & _
                    " 0, 0, " & _
                    " " & Val(dblConsumtion) * dblOverAgeValue & ", " & _
                    " 0,0, " & _
                    " null,null, " & _
                    " 1, 1,'" & CommonFxn.User.ID & "', getdate(), '" & CommonFxn.User.ID & "', getdate() ) "
                If CommonFxn.ExecuteQuery(strQry) < 0 Then
                    ErrorMessage = " Activity Detail could not Insert!"
                    Return False
                End If
            End If
            ' Save Input Material
            If Not IsDBNull(dvActivity(j).Item("Input_Material")) Then
                If Trim(dvActivity(j).Item("Input_Material")) <> "" Then
                    If Not SaveInputMat(strpRowMrpID, strActivityCSRowID, Trim(IIf(IsDBNull(dvActivity(j).Item("Input_Material")), "", dvActivity(j).Item("Input_Material"))), Trim(ds.Tables(0).Rows(0).Item("activtyID")), _
                                 Val(IIf(IsDBNull(dvActivity(j).Item("Input_Qty")), 0, dvActivity(j).Item("Input_Qty"))), Val(IIf(IsDBNull(dvActivity(j).Item("IsItem")), 0, dvActivity(j).Item("IsItem")))) Then
                        Return False
                    End If
                End If
            End If
            ' Save Output Material
            If IsDBNull(dvActivity(j).Item("Output_Material")) Then Continue For
            If Trim(dvActivity(j).Item("Output_Material")) = "" Then Continue For
            If Not SaveOutPutMat(strpRowMrpID, strActivityCSRowID, Trim(IIf(IsDBNull(dvActivity(j).Item("Output_Material")), "", dvActivity(j).Item("Output_Material"))), Trim(ds.Tables(0).Rows(0).Item("activtyID")), _
                          Val(IIf(IsDBNull(dvActivity(j).Item("Out_Qty")), 0, dvActivity(j).Item("Out_Qty"))), Trim(IIf(IsDBNull(dvActivity(j).Item("AddOnInfo")), "", dvActivity(j).Item("AddOnInfo")))) Then

                Return False
            End If

        Next
        Dim dvOverHead As DataView = New DataView(dtOverHead)
        dvOverHead.RowFilter = "MRPNO='" & Trim(strMRPNO) & "'"
        For k = 0 To dvOverHead.Count - 1
            If IsDBNull(dvOverHead(k).Item("Head_Name")) Then Continue For
            If Trim(dvOverHead(k).Item("Head_Name")) = "" Then Continue For
            strQry = " Select pGenRowID OverHeadID,(Case when GenID='125' then 8 else 9 end) as ComponentypeID from GenMst where GenID in ('125','120') and  Upper(Ltrim(rtrim(Isnull(MainDescr,''))))=Upper('" & Trim(IIf(IsDBNull(dvOverHead(k).Item("Head_Name")), "", dvOverHead(k).Item("Head_Name"))) & "') "
            ds = CommonFxn.GetData(strQry)
            If IsNothing(ds) Then
                ErrorMessage = " Invalid Over Heade!!"
                Return False
            ElseIf ds.Tables(0).Rows.Count < 1 Then
                ErrorMessage = " Invalid OverHead Name!!"
                Return False
            End If

            Dim strItemCSRowID As String = CommonFxn.GenerateNewID("EDIPOMRPCostSheet")
            Dim dblConsumtion As Double = 0
            strQry = "Insert into EDIPOMRPCostSheet (pRowID, LocID, POMRPHdrID, ComponentType, SeqNo, " & _
                " MaterialID,RMaterialID, ComponentID, ColorID, MaterialWidth, AddOnInfo, ComponentFormula, " & _
                " ComponentValueModified, Rate, BaseConsumption, WastePage, Consumption, ComponentValue, numVal1, numVal2, numVal3, " & _
                " PackType, CalFormulaID, CalFormulaL, CalFormulaW, CalFormulaH, CalFormulaNo, Weight,Buy,PackingMatCalType,PackingMatCalValue,TotalConsumptionQty,TotalRMaterialQty,ItemOQty,VendorID,CUnitID, " & _
                " recDirty, recEnable, recAddUser, recAddDt, recUser, recDt) " & _
                " Values ( '" & strItemCSRowID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                " '" & strpRowMrpID & "'," & Val(ds.Tables(0).Rows(0).Item("ComponentypeID")) & ", " & _
                " " & k + 1 & ", " & _
                " null,null,'" & ds.Tables(0).Rows(0).Item("OverHeadID") & "',null,0, '', " & _
                " 0,0," & Val(IIf(IsDBNull(dvOverHead(k).Item("Rate")), 0, dvOverHead(k).Item("Rate"))) & ",0,0, " & _
                " " & dblConsumtion & "," & Val(IIf(IsDBNull(dvOverHead(k).Item("Value")), 0, dvOverHead(k).Item("Value"))) & ",0,0,0,0, " & _
                " null ,0,0,0,0,0,0, " & _
                " 0, 0, " & _
                " " & Val(dblConsumtion) * dblOverAgeValue & ", " & _
                " 0,0, " & _
                " null,null, " & _
                " 1, 1,'" & CommonFxn.User.ID & "', getdate(), '" & CommonFxn.User.ID & "', getdate() ) "
            If CommonFxn.ExecuteQuery(strQry) < 0 Then
                ErrorMessage = " OverHead Detail could not Insert!"
                Return False
            End If
        Next
        Return True
    End Function
#End Region
#Region "Save Input Material"
    Public Function SaveInputMat(ByVal strPoMRPHdrID As String, ByVal poMrpCostSheetID As String, ByVal strMaterial As String, ByVal strPOMRPProcID As String, ByVal dblQty As Double, ByVal numVal As Integer) As Boolean
        Dim DatasetIM As DataSet
        If numVal = 1 Then
            strQry = " Select pRowID as MaterialID from ItemMst where Upper(ltrim(rtrim(ItemDescr)))=Upper('" & Trim(strMaterial) & "') or Upper(Left(rTrim(lTrim(ItemNo)), 2)+''+Convert(Varchar,Convert(Int,right(rTrim(lTrim(ItemNo)),8))))=Upper('" & Trim(strMaterial) & "')  or Upper(ltrim(rtrim(IntroCode)))=Upper('" & Trim(strMaterial) & "')"
        Else
            strQry = " Select pRowID as MaterialID from  vwMaterialMst where Upper(left(ItemNo,2)+''+Convert(Varchar,Convert(Int,right(ItemNo,8))))=Upper('" & Trim(strMaterial) & "') Or Upper(Ltrim(rtrim(Isnull(ItemDescr,''))))=Upper('" & Trim(strMaterial) & "') "
        End If
        DatasetIM = CommonFxn.GetData(strQry)
        If IsNothing(DatasetIM) Then
            ErrorMessage = " Invalid Input material!"
            Return False
        ElseIf DatasetIM.Tables(0).Rows.Count < 1 Then
            ErrorMessage = " Invalid Input material!"
            Return False
        End If
        Dim strNewRowID As String = CommonFxn.GenerateNewID("EDIPOMRPInputMaterial")
        strQry = " INSERT INTO EDIPOMRPInputMaterial (pRowID,LocID,POMRPHdrID,POMRPCostSheetID,MaterialID, " & _
                 " POMRPProcID,Quantity,recDirty,recEnable,recUser,recDt,recAddUser,recAddDt, numVal1) " & _
                  " VALUES('" & strNewRowID & "','" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                  " '" & strPoMRPHdrID & "' ,'" & poMrpCostSheetID & "'," & _
                  "'" & Trim(DatasetIM.Tables(0).Rows(0).Item("MaterialID")) & "', " & _
                  " '" & Trim(strPOMRPProcID) & "', " & _
                  " " & Val(dblQty) & ",  " & _
                  " 1,1,'" & CommonFxn.User.ID & "', getdate(), '" & CommonFxn.User.ID & "', getdate() , " & _
                  " '" & Trim(numVal) & "') "
        If CommonFxn.ExecuteQuery(strQry) < 0 Then
            ErrorMessage = "Could not save Input Material!"
            Return False
        End If
        Return True
    End Function
#End Region
#Region "Save Output Material"
    Public Function SaveOutPutMat(ByVal strPoMRPHdrID As String, ByVal poMrpCostSheetID As String, ByVal ItemName As String, ByVal strPOMRPProcID As String, ByVal dblQty As Double, ByVal strAddOnInfo As String) As Boolean
        Dim dsActivity As DataSet
        strQry = " Select pRowID as MaterialID from ItemMst where Upper(ltrim(rtrim(ItemDescr)))=Upper('" & Trim(ItemName) & "') or Upper(Left(rTrim(lTrim(ItemNo)), 2)+''+Convert(Varchar,Convert(Int,right(rTrim(lTrim(ItemNo)),8))))=Upper('" & Trim(ItemName) & "') or Upper(ltrim(rtrim(IntroCode)))=Upper('" & Trim(ItemName) & "') "
        ' strQry = " Select pRowID as MaterialID from ItemMst where Upper(ltrim(rtrim(ItemDescr)))=Upper('" & Trim(ItemName) & "') or Upper(rtrim(lTrim(IntroCode)))=Upper('" & Trim(ItemName) & "') "
        dsActivity = CommonFxn.GetData(strQry)
        If IsNothing(dsActivity) Then
            ErrorMessage = " Invalid Output material!"
            Return False
        ElseIf dsActivity.Tables(0).Rows.Count < 1 Then
            ErrorMessage = " Invalid Output material!"
            Return False
        End If

        Dim strNewRowID As String = CommonFxn.GenerateNewID("EDIPOMRPOutputMaterial")
        strQry = " INSERT INTO EDIPOMRPOutputMaterial(pRowID,LocID,POMRPHdrID,POMRPCostSheetID,MaterialID,POMRPProcID, " & _
                 " Quantity,recDirty,recEnable,recUser,recDt,recAddUser,recAddDt ,AddOnInfo) " & _
                 " VALUES ('" & strNewRowID & "','" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                 " '" & Trim(strPoMRPHdrID) & "', '" & poMrpCostSheetID & "'," & _
                 " '" & Trim(dsActivity.Tables(0).Rows(0).Item("MaterialID")) & "', " & _
                 " '" & Trim(strPOMRPProcID) & "', " & _
                  " " & Val(dblQty) & ", " & _
                   " 1,1,'" & CommonFxn.User.ID & "', getdate(), '" & CommonFxn.User.ID & "', getdate() , " & _
                    " '" & Trim(strAddOnInfo) & "') "
        If CommonFxn.ExecuteQuery(strQry) < 0 Then
            ErrorMessage = " Could not save Output Material!"
            Return False
        End If

        Return True
    End Function
#End Region
#Region "Save Raw Material"
    Public Function SaveRawMaterial(ByVal strCostSheet As String, ByVal strRM As String, ByVal strColorID As String, ByVal width As Double, ByVal QtyCal As Double, ByVal QTy As Double, ByVal Rate As Double, ByVal TotalAmt As Double, ByVal CUnit As String, ByVal StrProcessName As String, ByVal ProcessWestage As Double, ByVal strProcesRate As Double) As Boolean
        Dim strUnitId As String
        strQry = " Select pRowID as RMaterialID from  vwMaterialMst where Upper(left(ItemNo,2)+''+Convert(Varchar,Convert(Int,right(ItemNo,8))))=Upper('" & Trim(strRM) & "') Or Upper(Ltrim(rtrim(Isnull(ItemDescr,''))))=Upper('" & Trim(strRM) & "') " & _
                        " " & Chr(253) & " " & _
                       " Select PGenRowID as CUnitID  from genMst where GenID='050' and Upper(ltrim(rtrim(MainDescr)))=Upper('" & Trim(CUnit) & "') "
        ds = CommonFxn.GetData(strQry)
        If IsNothing(ds) Then
            ErrorMessage = " Invalid Raw material Code !!"
            Return False
        ElseIf ds.Tables(0).Rows.Count < 1 Then
            ErrorMessage = " Invalid Raw material Code !!"
            Return False
        End If
        If ds.Tables(1).Rows.Count < 1 Then
            strUnitId = ""
        Else
            strUnitId = ds.Tables(1).Rows(0).Item("CUnitID")
        End If
        Dim sNewRowID As String = CommonFxn.GenerateNewID("EDIPOMRPRawMaterial")
        strQry = "Insert into EDIPOMRPRawMaterial(pRowID,LocID,POMRPCSID,RMaterialID,ColorID,Width,QtyCalType,QtyCal,Qty,ReqTotalQty,Rate,TotalAmount,CUnitID,recDirty,recEnable,recUser,recDt,recAddUser,recAddDt) " & _
                 " Values('" & sNewRowID & "','" & CommonFxn.ApplicationValues.Item("Location") & "','" & strCostSheet & "', " & _
                 "'" & Trim(ds.Tables(0).Rows(0).Item("RMaterialID")) & "','" & Trim(strColorID) & "','" & Trim(width) & "'," & _
                 "" & Val(0) & "," & Val(QtyCal) & "," & Val(QTy) & "," & Val(QTy) & "," & Val(Rate) & "," & _
                 "" & Val(TotalAmt) & "," & _
                 "'" & Trim(strUnitId) & "'," & _
                 "1,1,'" & CommonFxn.User.ID & "', getdate(),'" & CommonFxn.User.ID & "', getdate()) "
        If CommonFxn.ExecuteQuery(strQry) < 0 Then
            ErrorMessage = "Could not Insert Raw Material Detail !"
            Return False
        End If
        If Not SaveRMatProcess(StrProcessName, strCostSheet, sNewRowID, _
            Trim(ds.Tables(0).Rows(0).Item("RMaterialID")), _
            ProcessWestage, strProcesRate, QTy) Then Return False

        Return True
    End Function
#End Region
#Region "Save Material Process"
    Public Function SaveRMatProcess(ByVal Process As String, ByVal StrCsID As String, ByVal strPOMRPRMID As String, ByVal strRMID As String, ByVal dblWastage As Double, ByVal dblRate As Double, ByVal TotaQty As Double) As Boolean
        strQry = "Select pGenRowID as ProcessID  from GenMst where GenID='045' and Numval3=8 and (Upper(rTrim(lTrim(Isnull(MainDescr,''))))=Upper('" & Trim(Process) & "') Or Upper(rTrim(lTrim(Isnull(MainDescr,''))))=Upper('" & Trim(Process) & "'))"
        ds = CommonFxn.GetData(strQry)
        If IsNothing(ds) Then
            ErrorMessage = "Invalid Process Name !"
            Return False
        ElseIf ds.Tables(0).Rows.Count < 1 Then
            ErrorMessage = "Invalid Process Name !"
            Return False
        End If
        Dim sNewRowID As String = CommonFxn.GenerateNewID("EDIPOMRPProcActivity")
        strQry = "Insert into EDIPOMRPProcActivity(pRowID,LocID,POMRPCSID,POMRPRMID,MaterialID,RMaterialID,ProcessID,SeqNo,WastePage,Rate,TotalQty,TotalOutQty,TotalValue,AddOnInfo,Processor, " & _
                " recDirty, recEnable, recAddUser, recAddDt, recUser, recDt) " & _
                " Values ( '" & sNewRowID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                " '" & StrCsID & "','" & strPOMRPRMID & "', '', " & _
                " '" & Trim(strRMID) & "', '" & Trim(ds.Tables(0).Rows(0).Item("ProcessID")) & "', '0', " & _
                " " & Val(dblWastage) & "," & Val(dblRate) & "," & Val(TotaQty) & "," & Val(TotaQty) & "," & Val(dblRate * TotaQty) & ",null,null, " & _
                " 1, 1,'" & CommonFxn.User.ID & "', getdate(), '" & CommonFxn.User.ID & "', getdate() ) "
        If CommonFxn.ExecuteQuery(strQry) < 0 Then
            ErrorMessage = "Could not Insert Raw Material Process s !"
            Return False
        End If

        Return True
    End Function
#End Region
#End Region

#Region "Validate Data"
    Public Function ValidateMrp() As Boolean
        Dim StrErrorMsg As String = ""
        Dim blnSave As Boolean
        Dim blncurr As Boolean

        '====================================== MRP ===========================================================
        For i = 0 To dtMrpHDr.Rows.Count - 1
            blncurr = True
            StrErrorMsg = ""
            If IsDBNull(dtMrpHDr.Rows(i).Item("BuyerPONo")) Then Continue For
            If Trim(dtMrpHDr.Rows(i).Item("BuyerPONo")) = "" Then Continue For
            If IsDBNull(dtMrpHDr.Rows(i).Item("Item_Code")) Then
                StrErrorMsg = IIf(Trim(StrErrorMsg) = "", "", StrErrorMsg & " ~ ") & " Item Code can not be blank!"
                blnSave = False
                blncurr = False
            ElseIf Trim(dtMrpHDr.Rows(i).Item("Item_Code")) = "" Then
                StrErrorMsg = IIf(Trim(StrErrorMsg) = "", "", StrErrorMsg & " ~ ") & " Item Code can not be blank!"
                blnSave = False
                blncurr = False
            End If
            If blncurr Then
                Dim HdrcolorID As String = ""
                Dim HdrColor As String = ""
                Dim dsColor As DataSet
                If Not IsDBNull(dtMrpHDr.Rows(i).Item("Color")) Then HdrColor = dtMrpHDr.Rows(i).Item("Color")
                strQry = " Select PGenRowID as ColorID from genMst where GenID='010' and Upper(ltrim(rtrim(MainDescr)))=Upper('" & Trim(HdrColor) & "')"
                dsColor = CommonFxn.GetData(strQry)
                If IsNothing(dsColor) Then HdrcolorID = ""
                If dsColor.Tables(0).Rows.Count > 0 Then HdrcolorID = Trim(dsColor.Tables(0).Rows(0).Item("ColorID"))

                strQry = " Select pIDtl.pRowID as ItemDtlID,iMst.pRowID as ItemID,Isnull(iMst.UnitID,'') as UnitID,Isnull(pIDtl.OrderQty,0) as ItemQty from PoHdr pHdr " & _
                    " Inner JOin PoItemHdr pIHdr on pIHdr.POID=pHdr.pRowID  " & _
                    " Inner Join POItemDtl pIDtl on pIDtl.poItemHdrID=pIHdr.pRowID " & _
                    " Inner Join ItemMst iMst on iMst.pRowID=pIDtl.ItemID " & _
                    " where Upper(ltrim(rtrim(pHdr.BuyerPONo)))='" & UCase(Trim(dtMrpHDr.Rows(i).Item("BuyerPONo"))) & "' and (Upper(Left(rTrim(lTrim(iMst.ItemNo)), 2)+''+Convert(Varchar,Convert(Int,right(rTrim(lTrim(iMst.ItemNo)),8))))='" & UCase(Trim(dtMrpHDr.Rows(i).Item("Item_Code"))) & "' Or Upper(Ltrim(rtrim(CustomerItemRef)))='" & UCase(Trim(dtMrpHDr.Rows(i).Item("Item_Code"))) & "')  and pHdr.PoType in ('21','26') " & IIf(Trim(HdrcolorID) = "", "", " and pIDtl.ColorID='" & Trim(HdrcolorID) & "'") & " "
                ds = CommonFxn.GetData(strQry)
                If IsNothing(ds) Then
                    blncurr = False
                    blnSave = False
                    StrErrorMsg = IIf(Trim(StrErrorMsg) = "", "", StrErrorMsg & " ~ ") & " BuyrePoNo or ItemCode not found in buyerease Data base "
                End If
                If ds.Tables(0).Rows.Count < 1 Then
                    blncurr = False
                    blnSave = False
                    StrErrorMsg = IIf(Trim(StrErrorMsg) = "", "", StrErrorMsg & " ~ ") & " BuyrePoNo or ItemCode not found in buyerease Data base "
                End If
            End If
            dtMrpHDr.Rows(i).Item("ErrorMsg") = StrErrorMsg
        Next
        '=========================================End ===============================================================
        '=========================================Material===========================================================
        For j = 0 To dtMaterial.Rows.Count - 1
            blncurr = True
            StrErrorMsg = ""
            If IsDBNull(dtMaterial.Rows(j).Item("Material_Code")) Then Continue For
            If Trim(dtMaterial.Rows(j).Item("Material_Code")) = "" Then Continue For
            If IsDBNull(dtMaterial.Rows(j).Item("Material_type")) Then
                StrErrorMsg = " Invalid Material Type!"
                blnSave = False
                blncurr = False
            End If
            If InStr("__02__11__12__71__", "_" & Format(Val(dtMaterial.Rows(j).Item("Material_type")), "00") & "_") < 1 Then
                StrErrorMsg = IIf(Trim(StrErrorMsg) = "", "", StrErrorMsg & " ~ ") & " Invalid Material Type!"
                blnSave = False
                blncurr = False
            End If

            Dim strMatCode As String = UCase(Trim(dtMaterial.Rows(j).Item("Material_Code")))
            If blncurr Then
                strQry = " Select pRowID as MaterialID from  vwMaterialMst where (Upper(left(ItemNo,2)+''+Convert(Varchar,Convert(Int,right(ItemNo,8))))=Upper('" & Trim(dtMaterial.Rows(j).Item("Material_Code")) & "') Or Upper(Ltrim(rtrim(Isnull(ItemDescr,''))))=ltrim(rtrim(Upper('" & Trim(dtMaterial.Rows(j).Item("Material_Code")) & "')))) and ItemTypeID='" & Trim(Format(Val(dtMaterial.Rows(j).Item("Material_type")), "00")) & "' "
                ds = CommonFxn.GetData(strQry)
                If IsNothing(ds) Then
                    blncurr = False
                    blnSave = False
                    StrErrorMsg = IIf(Trim(StrErrorMsg) = "", "", StrErrorMsg & " ~ ") & " material Code not find in Buyerease database"
                End If
                If ds.Tables(0).Rows.Count < 1 Then
                    blncurr = False
                    blnSave = False
                    StrErrorMsg = IIf(Trim(StrErrorMsg) = "", "", StrErrorMsg & " ~ ") & " material Code not find in Buyerease database"
                End If
            End If
           
            Dim dblBuyMake As Double = 0
            If Not IsDBNull(dtMaterial.Rows(j).Item("Buy_Make")) Then dblBuyMake = dtMaterial.Rows(j).Item("Buy_Make")
            If dblBuyMake = 1 Then
                '------------------------- RMMaterial---------------------------------------------------------------
                If IsDBNull(dtMaterial.Rows(j).Item("RMMaterial")) Then
                    blncurr = False
                    blnSave = False
                    StrErrorMsg = IIf(Trim(StrErrorMsg) = "", "", StrErrorMsg & " ~ ") & " Raw Material not find in Buyerease database"
                ElseIf Trim(dtMaterial.Rows(j).Item("RMMaterial")) = "" Then
                    blncurr = False
                    blnSave = False
                    StrErrorMsg = IIf(Trim(StrErrorMsg) = "", "", StrErrorMsg & " ~ ") & " Raw Material not find in Buyerease database"
                Else
                    strQry = " Select pRowID as RMaterialID from  vwMaterialMst where Upper(left(ItemNo,2)+''+Convert(Varchar,Convert(Int,right(ItemNo,8))))=Upper('" & Trim(dtMaterial.Rows(j).Item("RMMaterial")) & "') Or Upper(Ltrim(rtrim(Isnull(ItemDescr,''))))=Upper('" & Trim(dtMaterial.Rows(j).Item("RMMaterial")) & "') "
                    ds = CommonFxn.GetData(strQry)
                    If IsNothing(ds) Then
                        blncurr = False
                        blnSave = False
                        StrErrorMsg = IIf(Trim(StrErrorMsg) = "", "", StrErrorMsg & " ~ ") & " Raw Material not find in Buyerease database"
                    End If
                    If ds.Tables(0).Rows.Count < 1 Then
                        blncurr = False
                        blnSave = False
                        StrErrorMsg = IIf(Trim(StrErrorMsg) = "", "", StrErrorMsg & " ~ ") & " Raw Material not find in Buyerease database"
                    End If
                End If
                '----------------------------------------Process--------------------------------------------------------------
                If IsDBNull(dtMaterial.Rows(j).Item("Process_Name")) Then
                    blncurr = False
                    blnSave = False
                    StrErrorMsg = IIf(Trim(StrErrorMsg) = "", "", StrErrorMsg & " ~ ") & " Process Name not find in Buyerease database"
                ElseIf Trim(dtMaterial.Rows(j).Item("Process_Name")) = "" Then
                    blncurr = False
                    blnSave = False
                    StrErrorMsg = IIf(Trim(StrErrorMsg) = "", "", StrErrorMsg & " ~ ") & " Process Name not find in Buyerease database"
                Else
                    strQry = "Select pGenRowID as ProcessID  from GenMst where GenID='045' and Numval3=8 and (Upper(rTrim(lTrim(Isnull(MainDescr,''))))=Upper('" & Trim(dtMaterial.Rows(j).Item("Process_Name")) & "') Or Upper(rTrim(lTrim(Isnull(MainDescr,''))))=Upper('" & Trim(dtMaterial.Rows(j).Item("Process_Name")) & "'))"
                    ds = CommonFxn.GetData(strQry)
                    If IsNothing(ds) Then
                        blncurr = False
                        blnSave = False
                        StrErrorMsg = IIf(Trim(StrErrorMsg) = "", "", StrErrorMsg & " ~ ") & " Process Name not find in Buyerease database"
                    End If
                    If ds.Tables(0).Rows.Count < 1 Then
                        blncurr = False
                        blnSave = False
                        StrErrorMsg = IIf(Trim(StrErrorMsg) = "", "", StrErrorMsg & " ~ ") & " Process Name not find in Buyerease database"
                    End If
                End If
            End If
            dtMaterial.Rows(j).Item("ErrorMsg") = StrErrorMsg
        Next
        '======================================= End ================================================================================
        '======================================= Activity ===========================================================================
        For k = 0 To dtActivity.Rows.Count - 1
            StrErrorMsg = ""
            blncurr = True
            If IsDBNull(dtActivity.Rows(k).Item("Activity")) Then Continue For
            If Trim(dtActivity.Rows(k).Item("Activity")) = "" Then Continue For
            If blncurr Then
                strQry = " Select pGenRowID as activtyID from GenMst where GenID='045' and  Upper(Ltrim(rtrim(Isnull(MainDescr,''))))=Upper('" & Trim(dtActivity.Rows(k).Item("Activity")) & "') "
                ds = CommonFxn.GetData(strQry)
                If IsNothing(ds) Then
                    blnSave = False
                    blncurr = False
                    StrErrorMsg = IIf(Trim(StrErrorMsg) = "", "", StrErrorMsg & " ~ ") & " Activity not find in buyerease database"
                ElseIf ds.Tables(0).Rows.Count < 1 Then
                    blnSave = False
                    blncurr = False
                    StrErrorMsg = IIf(Trim(StrErrorMsg) = "", "", StrErrorMsg & " ~ ") & " Activity not find in buyerease database"
                End If
            End If
            Dim dblIsItem As Double = Val(dtActivity.Rows(k).Item("IsItem"))
            If Not IsDBNull(dtActivity.Rows(k).Item("Input_Material")) Then
                If dblIsItem = 1 Then
                    strQry = " Select pRowID as MaterialID from ItemMst where Upper(ltrim(rtrim(ItemDescr)))=Upper('" & Trim(dtActivity.Rows(k).Item("Input_Material")) & "') or Upper(Left(rTrim(lTrim(ItemNo)), 2)+''+Convert(Varchar,Convert(Int,right(rTrim(lTrim(ItemNo)),8))))=Upper('" & Trim(dtActivity.Rows(k).Item("Input_Material")) & "')  or Upper(ltrim(rtrim(IntroCode)))=Upper('" & Trim(dtActivity.Rows(k).Item("Input_Material")) & "')"
                Else
                    strQry = " Select pRowID as MaterialID from  vwMaterialMst where Upper(left(ItemNo,2)+''+Convert(Varchar,Convert(Int,right(ItemNo,8))))=Upper('" & Trim(dtActivity.Rows(k).Item("Input_Material")) & "') Or Upper(Ltrim(rtrim(Isnull(ItemDescr,''))))=Upper('" & Trim(dtActivity.Rows(k).Item("Input_Material")) & "') "
                End If
                ds = CommonFxn.GetData(strQry)
                If IsNothing(ds) Then
                    blnSave = False
                    blncurr = False
                    StrErrorMsg = IIf(Trim(StrErrorMsg) = "", "", StrErrorMsg & " ~ ") & " Invalide Input material"
                ElseIf ds.Tables(0).Rows.Count < 1 Then
                    blnSave = False
                    blncurr = False
                    StrErrorMsg = IIf(Trim(StrErrorMsg) = "", "", StrErrorMsg & " ~ ") & " Invalide Input material"
                End If
            End If
            If Not IsDBNull(dtActivity.Rows(k).Item("Output_Material")) Then
                strQry = " Select pRowID as MaterialID from ItemMst where Upper(ltrim(rtrim(ItemDescr)))=Upper('" & Trim(dtActivity.Rows(k).Item("Output_Material")) & "') or Upper(Left(rTrim(lTrim(ItemNo)), 2)+''+Convert(Varchar,Convert(Int,right(rTrim(lTrim(ItemNo)),8))))=Upper('" & Trim(dtActivity.Rows(k).Item("Output_Material")) & "') or Upper(ltrim(rtrim(IntroCode)))=Upper('" & Trim(dtActivity.Rows(k).Item("Output_Material")) & "') "
                ds = CommonFxn.GetData(strQry)
                If IsNothing(ds) Then
                    blnSave = False
                    blncurr = False
                    StrErrorMsg = IIf(Trim(StrErrorMsg) = "", "", StrErrorMsg & " ~ ") & " Invalide Output material"
                ElseIf ds.Tables(0).Rows.Count < 1 Then
                    blnSave = False
                    blncurr = False
                    StrErrorMsg = IIf(Trim(StrErrorMsg) = "", "", StrErrorMsg & " ~ ") & " Invalide Output material"
                End If
            End If
            dtActivity.Rows(k).Item("ErrorMsg") = StrErrorMsg
        Next
        '====================================== End =================================================================================
        '====================================== Over Head ===========================================================================
        For L = 0 To dtOverHead.Rows.Count - 1
            StrErrorMsg = ""
            blncurr = False
            If IsDBNull(dtOverHead.Rows(L).Item("Head_Name")) Then Continue For
            If Trim(dtOverHead.Rows(L).Item("Head_Name")) = "" Then Continue For
            strQry = " Select pGenRowID OverHeadID,(Case when GenID='125' then 8 else 9 end) as ComponentypeID from GenMst where GenID in ('125','120') and  Upper(Ltrim(rtrim(Isnull(MainDescr,''))))=Ltrim(rtrim(Upper('" & Trim(dtOverHead.Rows(L).Item("Head_Name")) & "'))) "
            ds = CommonFxn.GetData(strQry)
            If IsNothing(ds) Then
                StrErrorMsg = " Invalid Over Heade"
            ElseIf ds.Tables(0).Rows.Count < 1 Then
                StrErrorMsg = IIf(Trim(StrErrorMsg) = "", "", StrErrorMsg & " ~ ") & " Invalid OverHead Name!!"
            End If

            dtOverHead.Rows(L).Item("ErrorMsg") = StrErrorMsg
        Next
        '====================================== End =================================================================================
        Return blnSave
    End Function
#End Region

#Region "Export Excel File"
    'Public Sub PopulateSheet(ByVal DsExport As DataSet, ByVal File As String)
    '    If IsNothing(DsExport) Then Exit Sub
    '    Dim Window As Excel.Window
    '    Dim oXL As New Excel.Application '= CType(CreateObject("Excel.Application"), Excel.Application)
    '    Dim oWB As Excel.Workbook
    '    oXL.Visible = True
    '    oWB = oXL.Workbooks.Add
    '    For i = 0 To DsExport.Tables.Count - 1
    '        Dim dt As DataTable = DsExport.Tables(i)
    '        Dim oSheet As Excel.Worksheet
    '        Dim oRng As Excel.Range

    '        oSheet = CType(oWB.ActiveSheet, Excel.Worksheet)
    '        Dim dc As DataColumn
    '        Dim dr As DataRow
    '        Dim colIndex As Integer = 0
    '        Dim rowIndex As Integer = 0
    '        oXL.Visible = False
    '        For Each dc In dt.Columns
    '            oXL.Visible = False
    '            colIndex = colIndex + 1
    '            oXL.Cells(1, colIndex) = dc.ColumnName
    '        Next
    '        For Each dr In dt.Rows
    '            oXL.Visible = False
    '            rowIndex = rowIndex + 1
    '            colIndex = 0
    '            For Each dc In dt.Columns
    '                oXL.Visible = False
    '                colIndex = colIndex + 1
    '                oXL.Cells(rowIndex + 1, colIndex) = dr(dc.ColumnName)
    '            Next
    '        Next
    '        oSheet.Cells.Select()
    '        oSheet.Columns.AutoFit()
    '        oSheet.Rows.AutoFit()
    '        oXL.Visible = False
    '        oXL.UserControl = False
    '        oWB.SaveAs(File)
    '        oRng = Nothing
    '        oXL.Quit()
    '        ExcelCleanUp(oXL, oWB, oSheet)
    '    Next
    'End Sub
    'Private Sub ExcelCleanUp(ByVal oXL As Excel.Application, ByVal oWB As Excel.Workbook, ByVal oSheet As Excel.Worksheet)
    '    GC.Collect()
    '    GC.WaitForPendingFinalizers()
    '    System.Runtime.InteropServices.Marshal.FinalReleaseComObject(oXL)
    '    System.Runtime.InteropServices.Marshal.FinalReleaseComObject(oSheet)
    '    System.Runtime.InteropServices.Marshal.FinalReleaseComObject(oWB)
    '    oSheet = Nothing
    '    oWB = Nothing
    '    oXL = Nothing
    'End Sub

    Public Function ExportToExcel(ByVal dsExcel As DataSet) As Boolean
        If IsNothing(dsExcel) Then Return False
        Dim tmpdtMrp, tmpdtMat, tmpdtActivity, tmpdtOver As DataTable
        tmpdtMrp = dsExcel.Tables(0)
        tmpdtMat = dsExcel.Tables(1)
        tmpdtActivity = dsExcel.Tables(2)
        tmpdtOver = dsExcel.Tables(3)
        Dim dc As DataColumn
        Dim dr As DataRow
        Dim colIndexMRP, colIndexMat, colIndexAct, colIndexOver As Integer
        colIndexMRP = 0 : colIndexMat = 0 : colIndexAct = 0 : colIndexOver = 0
        Dim rowIndexMRP, rowIndexMat, rowIndexAct, rowIndexOver As Integer
        rowIndexMRP = 0 : rowIndexMat = 0 : rowIndexAct = 0 : rowIndexOver = 0
        Try
            Dim objExcel As New Excel.Application
            Dim bkWorkBook As Excel.Workbook
            Dim shWorkSheetMRP As Excel.Worksheet
            Dim shWorkSheetMat As Excel.Worksheet
            Dim shWorkSheetAct As Excel.Worksheet
            Dim shWorkSheetOver As Excel.Worksheet

            Dim i As Integer
            Dim j As Integer

            objExcel = New Excel.Application
            bkWorkBook = objExcel.Workbooks.Add
            shWorkSheetMRP = CType(bkWorkBook.ActiveSheet, Excel.Worksheet)
            shWorkSheetMRP.Name = "MRP"
            '======= MRP Hdr==============================================
           

            For Each dc In tmpdtMrp.Columns
                objExcel.Visible = False
                colIndexMRP = colIndexMRP + 1
                objExcel.Cells(1, colIndexMRP) = dc.ColumnName
            Next
            For Each dr In tmpdtMrp.Rows
                objExcel.Visible = False
                rowIndexMRP = rowIndexMRP + 1
                colIndexMRP = 0
                For Each dc In tmpdtMrp.Columns
                    objExcel.Visible = False
                    colIndexMRP = colIndexMRP + 1
                    objExcel.Cells(rowIndexMRP + 1, colIndexMRP) = dr(dc.ColumnName)
                Next
            Next
            '================== End ==========================================

            shWorkSheetMat = bkWorkBook.Worksheets.Add(, shWorkSheetMRP, , )
            shWorkSheetMat.Name = "Material"
            '======= MRP Hdr==============================================
            For Each dc In tmpdtMat.Columns
                objExcel.Visible = False
                colIndexMat = colIndexMat + 1
                objExcel.Cells(1, colIndexMat) = dc.ColumnName
            Next
            For Each dr In tmpdtMat.Rows
                objExcel.Visible = False
                rowIndexMat = rowIndexMat + 1
                colIndexMat = 0
                For Each dc In tmpdtMat.Columns
                    objExcel.Visible = False
                    colIndexMat = colIndexMat + 1
                    objExcel.Cells(rowIndexMat + 1, colIndexMat) = dr(dc.ColumnName)
                Next
            Next
            '================== End ==========================================
            shWorkSheetAct = bkWorkBook.Worksheets.Add(, shWorkSheetMat, , )
            shWorkSheetAct.Name = "Activity"
            '======= MRP Hdr==============================================
            For Each dc In tmpdtActivity.Columns
                objExcel.Visible = False
                colIndexAct = colIndexAct + 1
                objExcel.Cells(1, colIndexAct) = dc.ColumnName
            Next
            For Each dr In tmpdtActivity.Rows
                objExcel.Visible = False
                rowIndexAct = rowIndexAct + 1
                colIndexAct = 0
                For Each dc In tmpdtActivity.Columns
                    objExcel.Visible = False
                    colIndexAct = colIndexAct + 1
                    objExcel.Cells(rowIndexAct + 1, colIndexAct) = dr(dc.ColumnName)
                Next
            Next
            '================== End ==========================================
            shWorkSheetOver = bkWorkBook.Worksheets.Add(, shWorkSheetAct, , )
            shWorkSheetOver.Name = "Over_Head"
            '======= MRP Hdr==============================================
            For Each dc In tmpdtOver.Columns
                objExcel.Visible = False
                colIndexOver = colIndexOver + 1
                objExcel.Cells(1, colIndexOver) = dc.ColumnName
            Next
            For Each dr In tmpdtOver.Rows
                objExcel.Visible = False
                rowIndexOver = rowIndexOver + 1
                colIndexOver = 0
                For Each dc In tmpdtOver.Columns
                    objExcel.Visible = False
                    colIndexOver = colIndexOver + 1
                    objExcel.Cells(rowIndexOver + 1, colIndexOver) = dr(dc.ColumnName)
                Next
            Next

            objExcel.Visible = False
            objExcel.Application.DisplayAlerts = False
            Dim strFile As String = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationOutput) & "EDI\ErrorLog" & Trim(strErrorFilepRowID) & ".xlsx"
            'objExcel.ActiveWorkbook.SaveAs("E:\Vinay_Working\ErrorLog" + Trim(strErrorFilepRowID) + ".xls", -4143)
            objExcel.ActiveWorkbook.SaveAs(strFile)
            'bkWorkBook.SaveAs(strFile)
            objExcel.Quit()

            objExcel = Nothing

        Catch ex As Exception
            ErrorMessage = "Can't Genrate ErrorLog Because" + ex.ToString
            Return False
            'MsgBox(ex.ToString)
        End Try

        Dim proc As System.Diagnostics.Process
        For Each proc In System.Diagnostics.Process.GetProcessesByName("EXCEL")
            proc.Kill()
        Next

        Return True
    End Function
   
#End Region

End Class
