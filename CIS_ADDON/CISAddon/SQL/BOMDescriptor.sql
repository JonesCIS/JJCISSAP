Declare @Quantity as float
Declare @ItemCode as nvarchar(20)
Declare @FatherCode as nvarchar(20)
Declare @SCRBOM as nvarchar(MAX)
Declare @Seg as nvarchar(60)
DECLARE oitt_cursor CURSOR for
    Select code from oitt where code like 'BM1000001%'
OPEN oitt_cursor
FETCH NEXT FROM oitt_cursor into @FatherCode

WHILE @@FETCH_STATUS = 0
Begin
--Select @FatherCode

DECLARE itt1_cursor CURSOR for
    Select Code, Quantity  from itt1 where Father = @FatherCode order by code
	OPEN itt1_cursor
	set @SCRBOM = ''
	FETCH NEXT FROM itt1_cursor into @ItemCode, @Quantity
	WHILE @@FETCH_STATUS = 0
	Begin
	set @Seg = @ItemCode + CAST(':'  as nvarchar) + CAST(@Quantity as nvarchar)
	Select @Seg 
		if @SCRBOM = '' set @SCRBOM =  @Seg 
		else set @SCRBOM = @SCRBOM + ';' + @Seg 
		FETCH NEXT FROM itt1_cursor into @ItemCode, @Quantity
	end
	close itt1_cursor
	deallocate itt1_cursor

select @SCRBOM


FETCH NEXT FROM oitt_cursor into @FatherCode
set @SCRBOM = ''
end



close oitt_cursor
deallocate oitt_cursor

