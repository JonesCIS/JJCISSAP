
select * from gen_reference  where tablename = 'ExternalDataSourceReference'

update gen_reference
set Description = 'http://localhost/CISB1ToCIS/B1ToCIS_WS.asmx'
where tablename = 'ExternalDataSourceReference'



