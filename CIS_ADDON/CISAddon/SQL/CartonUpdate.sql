Select "U_JC1_Carton" from  ORDR 
--update ORDR set "U_JC1_Carton" = "U_JC1_Carton" + 'F'
Where Docentry in
(
Select t1.Docentry from 
"@CON_CIS_CARTON" t0
	inner join ORDR t1 on t1."U_JC1_Carton" = t0.Code
where 
t0."U_CON_Year" = '2016'
)

Select "U_JC1_Carton" from  RDR1
--update RDR1 set "U_JC1_Carton" = "U_JC1_Carton" + 'F'
Where Docentry in
(
Select t1.Docentry from 
"@CON_CIS_CARTON" t0
	inner join RDR1 t1 on t1."U_JC1_Carton" = t0.Code
where 
t0."U_CON_Year" = '2016'
)

Select "U_JC1_Carton" from  OPOR
--update OPOR set "U_JC1_Carton" = "U_JC1_Carton" + 'F'
Where Docentry in
(
Select t1.Docentry from 
"@CON_CIS_CARTON" t0
	inner join OPOR t1 on t1."U_JC1_Carton" = t0.Code
where 
t0."U_CON_Year" = '2016'
)

Select "U_JC1_Carton" from  POR1
--update POR1 set "U_JC1_Carton" = "U_JC1_Carton" + 'F'
Where Docentry in
(
Select t1.Docentry from 
"@CON_CIS_CARTON" t0
	inner join POR1 t1 on t1."U_JC1_Carton" = t0.Code
where 
t0."U_CON_Year" = '2016'
)

Select * from 
"@CON_CIS_CARTON"
--update "@CON_CIS_CARTON" set "Code" = "Code" + 'F', "Name" = "Code" + 'F'
where "U_CON_Year" = '2016'
