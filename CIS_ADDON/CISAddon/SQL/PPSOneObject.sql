declare @Docentry as integer
select @Docentry = MAX(docentry) from [@JC1_PPS1_HDR]
Select * from [@JC1_PPS1_HDR]
where DocEntry = @Docentry
Select * from [@JC1_PPS1_MAT]
where DocEntry = @Docentry
Select * from [@JC1_PPS1_OPER]
where DocEntry = @Docentry



