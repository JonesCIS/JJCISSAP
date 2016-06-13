select * from [@SCR_PERMITLIST]where U_TaxCode <> ''

select * from [@SCR_REQLIST]where U_TaxCode <> ''

Select * from [@SCR_STOREZIP] where U_PostalCode = '39999'

Select * from [@SCR_PERMITLIST] where U_state = 'GA'



select * from [@SCR_REQLIST]where  U_state = 'GA' and U_County = 'Fulton'



select t0.U_ItemCode, t0.U_Price, t0.U_Taxable from [@SCR_PERMITLIST] t0 
where t0.U_TaxCode = 'GAANCJ00' --'GAAMYJ' -- -- 
and t0.U_ItemCode = 'PMT-WH-TK-0001'


Select U_SCR_StoreCode, *  from ocrd


Select * from OPRC where DimCode = 5 and PrcCode = 'WH-HD'


Select case when (charindex('-', PrcCode) - 1)> 0 then
Substring(PrcCode, 1, (charindex('-', PrcCode) - 1)) 
else '' end [JobClass],
case when (charindex('-', PrcCode) - 1)> 0 then
Substring(PrcCode, (charindex('-', PrcCode) + 1), 100)
else '' end [JobOrig] 
from oprc where 
PrcCode = 'WH-HD'

Select  U_Market,  U_Store  from [@SCR_STOREZIP] where U_JobOrig = 'HD' 
and U_PostalCode  = '30097'


select cardcode from OCRD where U_SCR_CIS_Id = '1'

Select Itemcode + ':' + internalSN, itemName  from oins where customer = 'TEst'

Select * from [@SCR_PERMITLIST] where U_TaxCode = 'GAAMYJ'
