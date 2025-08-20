Partial Public Class ReportFxn

#Region " Generate - MRP Consumption Monitoring"
    Public Function MRPConsumptionMonitoring() As DataTable
        Dim strSql, sWhere, strValue, strTest As String

        Dim dt As New DataTable

        dt.Columns.Add("SNo", GetType(Integer))

        dt.Columns.Add("pRowID", GetType(String))

        dt.Columns.Add("MRPNO", GetType(String))

        dt.Columns.Add("POItemRowID", GetType(String))

        dt.Columns.Add("ActivityName", GetType(String))

        dt.Columns.Add("InputMaterial", GetType(String))
        dt.Columns.Add("OutputMaterial", GetType(String))

        dt.Columns.Add("PlannedInputQty", GetType(Decimal))
        dt.Columns.Add("PlannedOutputQty", GetType(Decimal))


        dt.Columns.Add("ActualInputQty", GetType(Decimal))
        dt.Columns.Add("ActualOutputQty", GetType(Decimal))

        dt.Columns.Add("DiffInputQty", GetType(Decimal))
        dt.Columns.Add("DiffOutputQty", GetType(Decimal))
        sWhere = ""
        'Where Start
        Select Case Val(arrParamString(24))
            Case 1, 98, 99           ' 1 - Receiving Period; 2 - Delivery Date; 98 - Date of Modified; 99 - Date of Creation
                strValue = IIf(Val(arrParamString(24)) = 99, "recAddDt", IIf(Val(arrParamString(24)) = 98, "recDt", "recAddDt"))
                sWhere &= " And MRP." & strValue & " >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " " & _
                    " And DateAdd(d, -1, MRP." & strValue & ") < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), intDtFormat) & " "
        End Select

        ' -- PO Status -------------------------------------------
        If Val(arrParamString(27)) < 99 Then

            Select Case Val(arrParamString(27))
                Case 0                      '00 -Open
                    sWhere &= " And Convert(int,MRP.Status) in (0)  "
                Case 75                      '10 - Pending to Approve
                    sWhere &= " And Convert(int,MRP.Status) in (75)  "
                Case 70                      '10 - Pending to Approve
                    sWhere &= " And Convert(int,MRP.Status) in (70)  "
                Case 20                     ' 20 - Hold
                    sWhere &= " And Convert(int,MRP.Status) in (20) "
                Case 50                     ' 50 - Cancelled
                    sWhere &= " And MRP.Status = '50' "
                Case 65                     ' 65 - Closed
                    sWhere &= " And MRP.Status = '65' "

                Case Else       ' ALL
                    ' DO Nothing
            End Select
        End If


        ' -- Search (PO No And Item No) ----------------------------------------------
        strValue = Trim(arrParamString(47))
        If Trim(strValue) <> "" Then
            sWhere &= " And (MRP.pRowID like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                       " Or Isnull(Activity.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                       " Or ISNULL(MainItem.ItemNo,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                       " Or ISNULL(MainItem.ItemDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%') "
        End If

        If Trim(arrParamString(81)) <> "" Then sWhere &= FrontObject.GetMultiSelectionHelp("POHdr.CustomerID", Trim(arrParamString(81)))
        If Trim(arrParamString(82)) <> "" Then sWhere &= FrontObject.GetMultiSelectionHelp("POHdr.VendorID", Trim(arrParamString(82)))
        If Trim(arrParamString(83)) <> "" Then sWhere &= FrontObject.GetMultiSelectionHelp("POHdr.BuyerID", Trim(arrParamString(83)))
        If Trim(arrParamString(84)) <> "" Then sWhere &= FrontObject.GetMultiSelectionHelp("POHdr.DeptID", Trim(arrParamString(84)))
        If Trim(arrParamString(86)) <> "" Then sWhere &= FrontObject.GetMultiSelectionHelp("CS.ComponentID", Trim(arrParamString(86)))
        strTest = ""
        If Trim(arrParamString(85)) <> "" Then strTest &= FrontObject.GetMultiSelectionHelp("JWO.VendorID", Trim(arrParamString(85)))

        'Where End

        strSql = "Select MRP.pRowID,MRP.POItemDtlID As POItemRowID,CS.pRowID AS CSID,CS.ComponentID,Isnull(Activity.MainDescr,'') As Activity, " & _
            "Count(inpmat.pRowID) AS InpCount ,Count(outmat.pRowID) AS OutCount " & _
            "from POMRPCostSheet CS " & _
            "Inner Join POMRPHdr MRP on MRP.pRowID=CS.POMRPHdrID " & _
            "Inner Join POItemDtl PODTL on PODTL.pRowID=MRP.POItemDtlID " & _
            "Inner Join POItemHdr POIHdr on POIHdr.pRowID=PODTL.POItemHdrID " & _
            "Inner Join POHdr POHdr on POHdr.pRowID=POIHdr.POID " & _
            "Left Join ItemMst MainItem on MainItem.pRowID=PODTL.ItemID " & _
            "Left Join GenMst Activity On Activity.pGenRowID = Isnull(CS.ComponentID,'') And Activity.numVal3=3 And Activity.GenID='045' " & _
            "Left Join POMRPInputMaterial inpmat on inpmat.POMRPCostSheetID=CS.pRowID " & _
            "Left Join POMRPOutputMaterial outmat on outmat.POMRPCostSheetID=CS.pRowID " & _
            "Where ComponentType=2 And CS.recEnable=1 And MRP.recEnable=1 " & sWhere & " " & _
            "Group By MRP.pRowID,MRP.POItemDtlID,CS.pRowID,CS.ComponentID,Isnull(Activity.MainDescr,'') " & _
            "Having Count(inpmat.pRowID)>0 Or Count(outmat.pRowID)>0 " & _
            "Order By MRP.pRowID,CS.pRowID "
        strSql &= "          " & Chr(253) & "            "

        strSql &= "Select " & _
            "(Case When IsNull(AInp.Numval1,0)>0 Then " & _
            "Isnull(Left(Item.ItemNo,2) + Convert(varchar,Convert(int,Substring(Item.ItemNo,3,8))),'') " & _
            "Else Isnull(Mat.ItemDescr,'') End) As ItemDescr, " & _
            "AInp.pRowID,AInp.POMRPHdrID,AInp.POMRPCostSheetID,AInp.MaterialID,AInp.Quantity,AInp.Numval1,Sum(IsNull(JWO.Qty,0)) As ActualQty " & _
            "from POMRPInputMaterial AInp  " & _
            "Inner Join POMRPCostSheet CS on CS.pRowID=AInp.POMRPCostSheetID " & _
            "Left Join GenMst Activity On Activity.pGenRowID = Isnull(CS.ComponentID,'') And Activity.numVal3=3 And Activity.GenID='045' " & _
            "Inner Join POMRPHdr MRP on MRP.pRowID=CS.POMRPHdrID " & _
            "Inner Join POItemDtl PODTL on PODTL.pRowID=MRP.POItemDtlID " & _
            "Inner Join POItemHdr POIHdr on POIHdr.pRowID=PODTL.POItemHdrID " & _
            "Inner Join POHdr POHdr on POHdr.pRowID=POIHdr.POID " & _
            "Left Join ItemMst MainItem on MainItem.pRowID=PODTL.ItemID " & _
            "Left Join vwMaterialMst Mat on Mat.pRowID=AInp.MaterialID " & _
            "Left Join ItemMst Item on Item.pRowID=AInp.MaterialID " & _
            "Left Join VPOInpMaterial_JWO JWO on JWO.MRPCostSheetID=CS.pRowID And JWO.MRPInputMaterialID=AInp.pRowID " & strTest & " " & _
            "Where CS.recEnable=1 And AInp.recEnable=1  AND CS.ComponentType=2 And MRP.recEnable=1 " & sWhere & "  " & _
            " " & _
            "Group By (Case When IsNull(AInp.Numval1,0)>0 Then Isnull(Left(Item.ItemNo,2) + Convert(varchar,Convert(int,Substring(Item.ItemNo,3,8))),'') Else Isnull(Mat.ItemDescr,'') End), " & _
            "AInp.pRowID,AInp.POMRPHdrID,AInp.POMRPCostSheetID,AInp.MaterialID,AInp.Quantity,AInp.Numval1 "

        strSql &= "          " & Chr(253) & "            "

        strSql &= "Select " & _
          "Isnull(Left(Item.ItemNo,2) + Convert(varchar,Convert(int,Substring(Item.ItemNo,3,8))),'') As ItemDescr, " & _
          "AOut.pRowID,AOut.POMRPHdrID,AOut.POMRPCostSheetID,AOut.MaterialID,AOut.Quantity,1 As Numval1,Sum(IsNull(JWO.Qty,0)) As ActualQty  " & _
          "from POMRPOutputMaterial AOut " & _
          "Inner Join POMRPCostSheet CS on CS.pRowID=AOut.POMRPCostSheetID " & _
          "Left Join GenMst Activity On Activity.pGenRowID = Isnull(CS.ComponentID,'') And Activity.numVal3=3 And Activity.GenID='045' " & _
          "Inner Join POMRPHdr MRP on MRP.pRowID=CS.POMRPHdrID " & _
          "Inner Join POItemDtl PODTL on PODTL.pRowID=MRP.POItemDtlID " & _
          "Inner Join POItemHdr POIHdr on POIHdr.pRowID=PODTL.POItemHdrID " & _
          "Inner Join POHdr POHdr on POHdr.pRowID=POIHdr.POID " & _
          "Left Join ItemMst MainItem on MainItem.pRowID=PODTL.ItemID " & _
          "Left Join ItemMst Item on Item.pRowID=AOut.MaterialID " & _
          "Left Join VPOOutMaterial_JWO JWO on JWO.MRPCostSheetID=CS.pRowID And JWO.MRPOutputMaterialID=AOut.pRowID " & strTest & " " & _
          "Where CS.recEnable=1 And AOut.recEnable=1 AND CS.ComponentType=2 And MRP.recEnable=1 " & sWhere & "  " & _
          "Group By Isnull(Left(Item.ItemNo,2) + Convert(varchar,Convert(int,Substring(Item.ItemNo,3,8))),''), " & _
          "AOut.pRowID,AOut.POMRPHdrID,AOut.POMRPCostSheetID,AOut.MaterialID,AOut.Quantity "

        Dim ds As DataSet
        ds = CommonFxn.GetData(strSql)


        If Not IsNothing(ds) Then
            Dim blnGB1 As Boolean
            Dim MRPID, CSID As String
            Dim i As Integer = 0 : MRPID = ""
            While i < ds.Tables(0).Rows.Count             ' Group 1 Loop
                MRPID = Trim(ds.Tables(0).Rows(i).Item("pRowID"))
                blnGB1 = False
                Do While i < ds.Tables(0).Rows.Count             ' Group 2 Loop
                    If MRPID <> ds.Tables(0).Rows(i).Item("pRowID") Then Exit Do
                    CSID = ds.Tables(0).Rows(i).Item("CSID")
                    Dim dr As DataRow = dt.NewRow
                    dr("pRowID") = Trim(ds.Tables(0).Rows(i).Item("pRowID"))
                    dr("POItemRowID") = Trim(ds.Tables(0).Rows(i).Item("POItemRowID"))
                    If Not blnGB1 And Trim(MRPID) <> "" Then
                        dr("MRPNO") = Trim(ds.Tables(0).Rows(i).Item("pRowID"))
                        blnGB1 = True
                    End If
                    dr("ActivityName") = Trim(ds.Tables(0).Rows(i).Item("Activity"))


                    Dim drInp, drOut As DataRow()
                    drInp = ds.Tables(1).Select("POMRPCostSheetID='" & CSID & "' ")
                    drOut = ds.Tables(2).Select("POMRPCostSheetID='" & CSID & "' ")

                    If drInp.Length > 0 Then
                        dr("InputMaterial") = Trim(drInp(0).Item("ItemDescr"))
                        dr("PlannedInputQty") = Val(drInp(0).Item("Quantity"))
                        dr("ActualInputQty") = Val(drInp(0).Item("ActualQty"))
                        dr("DiffInputQty") = Val(drInp(0).Item("Quantity")) - Val(drInp(0).Item("ActualQty"))
                    End If

                    If drOut.Length > 0 Then
                        dr("OutputMaterial") = Trim(drOut(0).Item("ItemDescr"))
                        dr("PlannedOutputQty") = Val(drOut(0).Item("Quantity"))
                        dr("ActualOutputQty") = Val(drOut(0).Item("ActualQty"))
                        dr("DiffOutputQty") = Val(drOut(0).Item("Quantity")) - Val(drOut(0).Item("ActualQty"))
                    End If

                    dt.Rows.Add(dr)

                    If drInp.Length > 1 Or drOut.Length > 1 Then
                        'Multiple Material in Activity Start
                        Dim iMaxRow As Integer
                        iMaxRow = IIf(drInp.Length > drOut.Length, drInp.Length, drOut.Length)
                        For M = 1 To iMaxRow - 1
                            Dim dr1 As DataRow = dt.NewRow
                            dr("pRowID") = Trim(ds.Tables(0).Rows(i).Item("pRowID"))
                            dr("POItemRowID") = Trim(ds.Tables(0).Rows(i).Item("POItemRowID"))
                            'Input Section
                            If M < drInp.Length Then
                                dr1("InputMaterial") = Trim(drInp(M).Item("ItemDescr"))
                                dr1("PlannedInputQty") = Val(drInp(M).Item("Quantity"))
                                dr1("ActualInputQty") = Val(drInp(M).Item("ActualQty"))
                                dr1("DiffInputQty") = Val(Val(drInp(M).Item("Quantity")) - Val(drInp(M).Item("ActualQty")))
                            End If
                            'Input Section


                            'Output Section
                            If M < drOut.Length Then
                                dr1("OutputMaterial") = Trim(drOut(M).Item("ItemDescr"))
                                dr1("PlannedOutputQty") = Val(drOut(M).Item("Quantity"))
                                dr1("ActualOutputQty") = Val(drOut(M).Item("ActualQty"))
                                dr1("DiffOutputQty") = Val(drOut(M).Item("Quantity")) - Val(drOut(M).Item("ActualQty"))
                            End If
                            'Output Section


                            dt.Rows.Add(dr1)
                        Next
                        'Multiple Material in Activity End
                    End If

                    i += 1
                Loop

            End While


            'For M = 0 To ds.Tables(0).Rows.Count - 1

            '    MRPID = Trim(ds.Tables(0).Rows(M).Item("pRowID"))
            '    ActivityID = Trim(ds.Tables(0).Rows(M).Item("ComponentID"))
            '    CSID = Trim(ds.Tables(0).Rows(M).Item("CSID"))


            '    Dim dr As DataRow = dt.NewRow
            '    dr("SNo") = M
            '    dr("pRowID") = Trim(ds.Tables(0).Rows(M).Item("pRowID"))
            '    dr("MRPNO") = Trim(ds.Tables(0).Rows(M).Item("pRowID"))
            '    dr("ActivityName") = Trim(ds.Tables(0).Rows(M).Item("Activity"))


            '    'dr("InputMaterial") = Trim(ds.Tables(0).Rows(M).Item("pRowID"))
            '    'dr("OutputMaterial") = Trim(ds.Tables(0).Rows(M).Item("pRowID"))
            '    'dr("PlannedInputQty") = Trim(ds.Tables(0).Rows(M).Item("pRowID"))
            '    'dr("PlannedOutputQty") = Trim(ds.Tables(0).Rows(M).Item("pRowID"))
            '    'dr("ActualInputQty") = Trim(ds.Tables(0).Rows(M).Item("pRowID"))
            '    'dr("ActualOutputQty") = Trim(ds.Tables(0).Rows(M).Item("pRowID"))
            '    'dr("DiffInputQty") = Trim(ds.Tables(0).Rows(M).Item("pRowID"))
            '    'dr("DiffOutputQty") = Trim(ds.Tables(0).Rows(M).Item("pRowID"))

            '    dt.Rows.Add(dr)

            'Next



        End If






        MRPConsumptionMonitoring = dt




    End Function
#End Region
End Class
