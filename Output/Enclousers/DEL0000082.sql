 Select vd.pRowID, ISNULL(vd.PoNo,'') As PoNo,ISNULL(vd.TempPoNo,0) As TempPoNo,         
  ISNULL(vd.VendorID,'') as VendorID , ISNULL(Ven.DisplayName,'') as Vendor,
  ISNULL(vd.VendorContact,'') As VendorContact, ISNULL(vd.CompanyID,'') As CompanyID, 
  ISNULL(Comp.DisplayName,'') As Company,ISNULL(vd.TeamID,'') As TeamID,  ISNULL(Team.TeamDescr,'') as Team,                     
  ISNULL(COUM.UserName,'') As TeamCoOrdinator, IsNUll( vd.MRID,'') as MRID ,ISNULL(umMR.UserName,'') as MR,       
  ISNULL(vd.date,'') As Date,ISNULL(vd.deliverytarget,'') As DelDate,
  ISNULL(vd.Padding,'') As Padding,ISNULL(vd.AdvAmount,'') As AdvAmount,
  ISNULL(vd.Remarks,'') As Remarks,'' As ColorID, ISNULL(vd.TermID,'') as TermID,ISNull(DateAdd(ss,2,vd.recAddDt),getdate()) as recAddDt,   
 DateAdd(ss,2,vd.recDt) recDt,  ISNULL(um.UserName,'') As recUserName,ISNULL(vd.Status,0) as Status ,  ISNULL(Addum.UserName,'') As recAddUserName, 1 As TeamMode,     
 (Select Count(*) from Enclosures e2 Where e2.ContextType = '86' And e2.ContextID = vd.pRowID And e2.IsMandatory = 0) As EnclCount, 
 (Select Count(*) from Enclosures e2 Where e2.ContextType = '86' And e2.ContextID = vd.pRowID And e2.IsMandatory = 1) As MandatoryEnclCount
  From PO_VendorHdr vd  
  Left Join AssoHeader Ven On Ven.pRowID = vd.VendorID  
  Left Join AssoHeader Comp On Comp.pRowID = vd.CompanyID  
     Left Join TeamHdr Team On Team.pRowID = vd.TeamID  
     Left Join UserMaster COUM On COUM.pUserID= Team.CoUserID  
   Left Join SubTeamHeader umMR on umMR.pRowID = vd.MRTeam   
  Left Join UserMaster um On um.pUserID = vd.recUser  
   Left Join UserMaster Addum On Addum.pUserID = vd.recAddUser 
Where 1=1
                      
                      



SELECT VnItm.pRowID,ISNULL(VnItm.ItemCode,'') as 'ItemCode', 
ISNULL(VnItm.Particulars,'') as 'Particulars', ISNULL(VnItm.Qty,'') as 'Qty', 
ISNULL(VnItm.VendorID,'') as 'VendorID', ISNULL(SC.ColorID,'') as 'ColorID', 
ISNULL(genColor.MainDescr,'') as 'Color',ISNULL(VnItm.Price,'') as 'Price',   
 ISNULL(VnItm.DeliveryDate,'') as 'DeliveryDate',ISNULL(VnItm.Revision,'') as 'Revision', 
ISNULL(VnItm.SampleRequestID,'') as 'SampleRequestID',VnItm.StyleID, 0 as 'ToRemove'   
FROM PO_VendorDtl VnItm    
Inner Join PO_VendorHdr Hdr on Hdr.pRowID=VnItm.VendorHrdID   
Left Join StyleColor SC on SC.pRowID = VnItm.StyleID   
Left Join GenMst genColor on genColor.pGenRowID = SC.ColorID   
Where 1=1 



Select * from helpsubsystem where Caption like '% Contact %'