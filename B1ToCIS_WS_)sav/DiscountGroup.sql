Select MIN(T1."Discount") from OEDG T0 
inner join EDG1 T1 on T1."AbsEntry" = T0."AbsEntry"
where 
(t0."Type" = 'A' and t0."ObjCode" = '0' 
	and ((t1."ObjType" = '52' 
		and t1."ObjKey" = '102') 
	or (t1."ObjType" = '4' 
		and t1."ObjKey" = 'Z300')))

-----
or
(t0."Type" = 'S' and t0."ObjCode" = 'C00002' 
	and ((t1."ObjType" = '52' 
		and t1."ObjKey" = '102') 
	or (t1."ObjType" = '4' 
		and t1."ObjKey" = 'Z300')))
-------		
or
(t0."Type" = 'C' and t0."ObjCode" = '104' 
and ((t1."ObjType" = '52' 
	and t1."ObjKey" = '102') 
	or (t1."ObjType" = '4' 
		and t1."ObjKey" = 'Z300')))





