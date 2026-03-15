/*
PREP STEP: Creating Database and importing Excel data - dbo.RAW_FILE
COMMENT: Before uploading the Raw Exel file, I changed the column names in the Excel file
*/

Create DATABASE JM_OP_DB

Use JM_OP_DB

Select 
	*
From
	RAW_FILE

/*
1: Creating table JM_SalesTeam and inserting data
COMMENT:The table JM_SalesTeam can be populated also with using Union operator combined with Delete from command.For the purpose of the 
		project I decided to present the Unpivot operator as shown below. In both of the cases I got the same results - 130 records,
		however the Unpivot operator gave me more clear results in aspect of not showing null values as if they have never existed, where as 
		the Union operator was showing the Null values which had to be removed from the table, which at the end showed the results as if 
		there was data but was deleted from the table.
		Initially I got 130 rows, but because of the tesing of excercise 10, I replaced the NULL with 'NULL' as tekst and now it treats it as 
		data not as empty and the total number of rows is now 131.
*/

--drop table JM_SalesTeam

Create Table JM_SalesTeam
(
	SalesTeamId int identity(1,1) primary key,
	[Name] nvarchar(50),
	PositionDescription nvarchar(50)
)

If object_id ('Pr_JM_SalesTeam','P') is not null
Drop Procedure Pr_JM_SalesTeam

Create or Alter Procedure Pr_JM_SalesTeam
As
Begin
	
	Truncate table JM_SalesTeam

	Insert into JM_SalesTeam
	Select Distinct
		[Name],
		PositionDescription
	From
		(
			Select
				[Sales Director],
				[Lead Negotiator],
				[Strategic Key Account Manager],
				[Key Account Manager]
			From
				RAW_FILE
		) as SourceTable
		Unpivot
		(
			[Name] for PositionDescription in 
			([Sales Director], [Lead Negotiator], [Strategic Key Account Manager], [Key Account Manager])
		) as UnpivotedTable
	Order by
		PositionDescription desc
End;

Exec Pr_JM_SalesTeam

Select * From JM_SalesTeam

/*
COMMENT: Option with Union operator and Delete from command:

	Create or Alter Procedure Pr_JM_SalesTeam
	As
	Begin

		Truncate table JM_SalesTeam

		Insert into JM_SalesTeam ([Name], PositionDescription)
		Select Distinct 
			[Sales Director] as [Name],
			'Sales Director' as PositionDescription
		From 
			RAW_FILE
	
		Union all
			Select Distinct
				[Lead Negotiator],'Lead Negotiator' as PositionDescription
			From 
				RAW_FILE
		Union all
			Select Distinct
				[Strategic Key Account Manager],'Strategic Key Account Manager' as PositionDescription
			From 
				RAW_FILE
		Union all
			Select Distinct
				[Key Account Manager],'Key Account Manager' as PositionDescription
			From 
				RAW_FILE
		Order by
			[Name] asc

		Delete from JM_SalesTeam
		Where [Name] is NULL

	End;

	Exec Pr_JM_SalesTeam

	Select * From JM_SalesTeam
*/


/*
2: Creating table JM_Regions and inserting data
*/

--drop table JM_Regions

Create TABLE JM_Regions
(
	CountryId int identity(1,1) primary key,
	CountryName nvarchar(50),
	Region nvarchar(50)
)

If object_id ('Pr_JM_Regions','P') is not null
Drop Procedure Pr_JM_Regions

Create or Alter Procedure Pr_JM_Regions
As
Begin

	Truncate table JM_Regions

	Insert into JM_Regions
	Select Distinct
		Country,
		Region
	From
		RAW_FILE
	Order by 
		Country asc
End;

Exec Pr_JM_Regions

Select * From JM_Regions

/*
3: Creating table JM_Customers and inserting data
COMMENT:The CustomerID could not be set as primary key because it has no unique values. For the purpose of this Project, 
		I created another column CustomerKeyID which represents all the unique values given the combination of Customer 
		and CustomerGroup.
*/

--drop table JM_Customers

Create TABLE JM_Customers
(
	CustomerKeyID int identity (100001,1),
	CustomerId int,
	Customer nvarchar(50),
	CustomerGroup nvarchar(50)
)

If object_id ('Pr_JM_Customers','P') is not null
Drop Procedure Pr_JM_Customers

Create or Alter Procedure Pr_JM_Customers
As
Begin

	Truncate table JM_Customers

	Insert into JM_Customers
	Select Distinct
		Customer_ID,
		Customer,
		CustomerGroup
	From
		RAW_FILE
	Order by Customer_ID asc

End;

Exec Pr_JM_Customers

Select * From JM_Customers

--Select Distinct Concat (Customer,' ',CustomerGroup) From JM_Customers

/*
4: Creating table JM_Claims and inserting data
COMMENT:The number of records I got is 2048 which matches the number of rows from the dbo.RAW_File. I used the case 
		expression as presented below, in case of future updates of the table for example 2026 Q1, to allow the 
		table to be populated  with last days of the newly added quarters or years. For the join it gave the same 
		results not depending on the type of join so I used just join. I also used join with composite conditions, because 
		both of the joining tables do not have one unique key that is contained in the raw table.
*/

--drop table JM_Claims

Create TABLE JM_Claims
(
	ClaimId nvarchar(50),
	Sales_Director nvarchar(50),
	Lead_Negotiator nvarchar(50),
	Strategic_Key_Account_Manager nvarchar(50),
	Key_Account_Manager nvarchar(50),
	CustomerId int, 
	CountryId int, 
	[Claim/Pricing_Action_Category] nvarchar(50),
	[Status] nvarchar(50),
	[EstimatedDamage/PricingActionAmount(IL1)_Mil_GBP] decimal(20, 10) NULL,
	[CalculatedDamage/PricingActionAmount(IL2)_Mil_GBP] decimal(20, 10) NULL,
	Time_Period nvarchar(50)
)

If object_id ('Pr_JM_Claims','P') is not null
Drop Procedure Pr_JM_Claims

Create or Alter Procedure Pr_JM_Claims
As 
Begin

	Truncate table JM_Claims

	Insert into JM_Claims
	Select
		rf.[Claim/PricingAction_ID],
		rf.[Sales Director],
		rf.[Lead Negotiator],
		rf.[Strategic Key Account Manager],
		rf.[Key Account Manager],
		c.CustomerId,
		r.CountryId,
		rf.[Claim/PricingActionCategory],
		rf.[Status],
		rf.[EstimatedDamage/PricingActionAmount(IL1)_Mil_GBP],
		rf.[CalculatedDamage/PricingActionAmount(IL2)_Mil_GBP],
		Case
			When rf.TimePeriod like 'FY %' Then datefromparts(Cast(Right(TimePeriod,4) As int),12,31)
			When rf.TimePeriod like '% Q1' Then datefromparts(Cast(Left(TimePeriod,4) As int),03,31)
			When rf.TimePeriod like '% Q2' Then datefromparts(Cast(Left(TimePeriod,4) As int),06,30)
			When rf.TimePeriod like '% Q3' Then datefromparts(Cast(Left(TimePeriod,4) As int),09,30)
			When rf.TimePeriod like '% Q4' Then datefromparts(Cast(Left(TimePeriod,4) As int),12,31)
			Else Null
		End
	From
		RAW_FILE as rf
		join JM_Regions as r on rf.Country = r.CountryName and rf.Region = r.Region
		join JM_Customers as c on rf.Customer = c.Customer and rf.CustomerGroup = c.CustomerGroup

End;

Exec Pr_JM_Claims

Select * From JM_Claims


/*
5: Creating table JM_ClaimDetails and inserting data
*/

--drop table JM_ClaimDetails

Create TABLE JM_ClaimDetails
(
	ClaimId nvarchar(50),
	SelectedCurrency nvarchar(5),
	Budget_M_LC decimal (20, 10),
	[Actual/ForecastedDamage_M_LC] decimal (20, 10),
	OpportunityIdentified_M_LC decimal (20, 10),
	OpportunitySubmitted_M_LC decimal (20, 10),
	ExpectedOfferFromOEM_M_LC decimal (20, 10),
	[AgreementNegotiated&ApprovedByFinance_M_LC] decimal (20, 10),
	AgreementNegotiatedForSIP_M_LC decimal (20, 10),
	InvoicedForFinance_M_LC decimal (20, 10),
	InvoicedForSIP_M_LC decimal (20, 10)
)

If object_id ('Pr_JM_ClaimDetails','P') is not null
Drop Procedure Pr_JM_ClaimDetails

Create or Alter Procedure Pr_JM_ClaimDetails
As
Begin

	Truncate table JM_ClaimDetails

	Insert Into JM_ClaimDetails
	Select
		[Claim/PricingAction_ID],
		SelectedCurrency,
		Budget_M_LC,
		[Actual/ForecastedDamage_M_LC],
		OpportunityIdentified_M_LC,
		OpportunitySubmitted_M_LC,
		ExpectedOfferFromOEM_M_LC,
		[AgreementNegotiated&ApprovedByFinance_M_LC],
		AgreementNegotiatedFor_SIP_M_LC,
		InvoicedForFinance_M_LC,
		InvoicedForSIP_M_LC
	From
	RAW_FILE

End;

Exec Pr_JM_ClaimDetails

Select * From JM_ClaimDetails

/*
6: Creating table CurrencyRates and inserting data
*/

--drop table CurrencyRates

Create table CurrencyRates
(
	ID int identity(1,1),
	RateDate date,
	CurrencyDigit varchar(3),
	CurrencyCode varchar(3),
	Unit int,
	Rate decimal(14,4),
	RateToGBP decimal(14,4)
)

Truncate Table CurrencyRates

Insert into 
	CurrencyRates (RateDate, CurrencyDigit, CurrencyCode, Unit, Rate)
Select
	[Date],
	Cast (CurrencyDigit as varchar(3)),
	CurrencyCode,
	Unit,
	MiddleExchangeRate
From
	KursnaLista;

--Select * From KursnaLista

--Select * From CurrencyRates

if object_Id('tempdb..#GBP') is not null
drop table #GBP

Select distinct
	RateDate,
	Rate
Into
	#GBP
From
	CurrencyRates
Where
	CurrencyCode = 'GBP';

--Select * From #GBP

Update 
	CurrencyRates
Set 
	RateToGBP = 
	(
	Case When r.Rate = 0 Then 0
	Else r.Rate/#GBP.Rate
	End
	)
From
	CurrencyRates as r
	join #GBP on r.RateDate = #GBP.RateDate;

Select * From CurrencyRates


/*
7.	JM_ViewClaimDetailsGBP 
*/

Create or Alter view JM_ViewClaimDetailsGBP
As
Select
	cd.ClaimId,
	Case 
		When cd.SelectedCurrency = 'GBP' Then 'GBP'
		Else 'GBP'
	End as SelectedCurrency_GBP,

	Case
		When cd.SelectedCurrency = 'GBP' Then cd.Budget_M_LC
		Else cd.Budget_M_LC * cr.RateToGBP
	End as Budget_M_GBP,

	Case 
		When cd.SelectedCurrency = 'GBP' Then cd.[Actual/ForecastedDamage_M_LC]
		Else cd.[Actual/ForecastedDamage_M_LC] * cr.RateToGBP
	End as [Actual/ForecastedDamage_M_GBP],

	Case 
		When cd.SelectedCurrency = 'GBP' Then cd.OpportunityIdentified_M_LC
		Else cd.OpportunityIdentified_M_LC * cr.RateToGBP
	End as OpportunityIdentified_M_GBP,

	Case 
		When cd.SelectedCurrency = 'GBP' Then cd.OpportunitySubmitted_M_LC
		Else cd.OpportunitySubmitted_M_LC * cr.RateToGBP
	End as OpportunitySubmitted_M_GBP,

	Case 
		When cd.SelectedCurrency = 'GBP' Then cd.ExpectedOfferFromOEM_M_LC
		Else cd.ExpectedOfferFromOEM_M_LC * cr.RateToGBP
	End as ExpectedOfferFromOEM_M_GBP,

	Case 
		When cd.SelectedCurrency = 'GBP' Then cd.[AgreementNegotiated&ApprovedByFnance_M_LC]
		Else cd.[AgreementNegotiated&ApprovedByFnance_M_LC] * cr.RateToGBP
	End as [AgreementNegotiated&ApprovedByFinance_M_GBP],

	Case 
		When cd.SelectedCurrency = 'GBP' Then cd.AgreementNegotiatedForSIP_M_LC
		Else cd.AgreementNegotiatedForSIP_M_LC * cr.RateToGBP
	End as AgreementNegotiatedForSIP_M_GBP,

	Case 
		When cd.SelectedCurrency = 'GBP' Then cd.InvoicedForFinance_M_LC
		Else cd.InvoicedForFinance_M_LC * cr.RateToGBP
	End as InvoicedForFinance_M_GBP,

	Case 
		When cd.SelectedCurrency = 'GBP' Then cd.InvoicedForSIP_M_LC
		Else cd.InvoicedForSIP_M_LC * cr.RateToGBP
	End as InvoicedForSIP_M_GBP 

From 
	JM_ClaimDetails as cd
	Left join JM_Claims as c on cd.ClaimID = c.ClaimId
	Left Join CurrencyRates as cr on c.Time_Period = cr.RateDate and cd.SelectedCurrency = cr.CurrencyCode;


Select * From JM_ViewClaimDetailsGBP
Select * From JM_ClaimDetails
--Select * From JM_Claims
--Select * From CurrencyRates

/*
8.	JM_ClaimsPLFinanceTracking
	COMMENT: Although it was not requested, I created a procedure because I needed it in the excercise 10. 
	Unfortunatelly my table was populated in a way that the existing numbers are lets say unpivoted and inserted into the table, however this way does not 
	cover new inserts in the Raw_File, meaning 	if I add new column for example 'P&L_2025-04' in the Raw_File it will not be unpivoted and inserted 
	into the table JM_ClaimsPLFinanceTracking unless I do it manually (which makes this procedure unnecessary) or I write another query.
*/

Create table JM_ClaimsPLFinanceTracking
(
	ClaimId nvarchar(80),
	[Date] nvarchar(80),
	BalanceInLC decimal(20, 10)
)

If object_id ('Pr_JM_ClaimsPLFinanceTracking','P') is not null
Drop Procedure Pr_JM_ClaimsPLFinanceTracking

Create or Alter Procedure Pr_JM_ClaimsPLFinanceTracking
As
Begin

	Truncate table JM_ClaimsPLFinanceTracking

	Insert into JM_ClaimsPLFinanceTracking (ClaimId, [Date], BalanceInLC)
		Select distinct [Claim/PricingAction_ID],'P&L_2024-04', [P&L_2024-04] From Raw_File
	Union
		Select distinct [Claim/PricingAction_ID],'P&L_2024-05', [P&L_2024-05] From Raw_File
	Union
		Select distinct [Claim/PricingAction_ID],'P&L_2024-06', [P&L_2024-06] From Raw_File
	Union
		Select distinct [Claim/PricingAction_ID],'P&L_2024-07', [P&L_2024-07] From Raw_File
	Union 
		Select distinct [Claim/PricingAction_ID],'P&L_2024-08', [P&L_2024-08] From Raw_File
	Union 
		Select distinct [Claim/PricingAction_ID],'P&L_2024-09', [P&L_2024-09] From Raw_File
	Union 
		Select distinct [Claim/PricingAction_ID],'P&L_2024-10', [P&L_2024-10] From Raw_File
	Union 
		Select distinct [Claim/PricingAction_ID],'P&L_2024-11', [P&L_2024-11] From Raw_File
	Union 
		Select distinct [Claim/PricingAction_ID],'P&L_2024-12', [P&L_2024-12] From Raw_File
	Union 
		Select distinct [Claim/PricingAction_ID],'P&L_2025-01', [P&L_2025-01] From Raw_File
	Union 
		Select distinct [Claim/PricingAction_ID],'P&L_2025-02', [P&L_2025-02] From Raw_File
	Union 
		Select distinct [Claim/PricingAction_ID],'P&L_2025-03', [P&L_2025-03] From Raw_File

End;

Exec Pr_JM_ClaimsPLFinanceTracking

Select * from JM_ClaimsPLFinanceTracking order by ClaimId

/*
9.	JM_ViewClaimsPLFinanceTrackingGBP
*/

Create or Alter view JM_ViewClaimsPLFinanceTrackingGBP
As
Select	
	plf.ClaimId,
	plf.[Date],
	--cd.SelectedCurrency as OriginalCurrency,
	--plf.BalanceinLC,
	Case
		When cd.SelectedCurrency = 'GBP' Then plf.BalanceinLC
		Else plf.BalanceinLC * cr.RateToGBP
	End as BalanceInGBP
	--c.Time_Period,
	--cr.RateToGBP
From JM_ClaimsPLFinanceTracking as plf
Left join JM_ClaimDetails as cd on plf.ClaimID = cd.ClaimId
Left join JM_Claims as c on plf.ClaimID = c.ClaimId
Left Join CurrencyRates as cr on c.Time_Period = cr.RateDate and cd.SelectedCurrency = cr.CurrencyCode

Select * from JM_ViewClaimsPLFinanceTrackingGBP

Select * from JM_ClaimsPLFinanceTracking

/*
10.	JM_InsUpdDelTool
*/

Select * From JM_Claims
Select * From JM_ClaimDetails
Select * From JM_ClaimsPLFinanceTracking Order by ClaimId
Select * From RAW_FILE
Select * from JM_Regions

If Object_ID('Load_JM_InsUpdDelTool', 'P') IS NOT NULL
Drop Procedure Load_JM_InsUpdDelTool

Create or Alter Procedure Load_JM_InsUpdDelTool
As
Begin

	Exec Pr_JM_Regions

	Exec Pr_JM_ClaimsPLFinanceTracking
		
	If Object_Id('tempdb..#TempRAW_FILE') is not null
	Drop Table #TempRAW_FILE

	Create Table #TempRAW_FILE
		(
			ClaimID nvarchar(80),
			Sales_Director nvarchar(80),
			Lead_Negotiator nvarchar(80),
			Strategic_Key_Account_Manager nvarchar(80),
			Key_Account_Manager nvarchar(80),
			CustomerId int,
			CountryId int,
			[Claim/Pricing_Action_Category] nvarchar(80),
			[Status] nvarchar(80),
			Time_Period date,
			SelectedCurrency nvarchar(80),
			[Budget_M_LC] decimal(20,10),
			[Actual/ForecastedDamage_M_LC] decimal(20,10),
			OpportunityIdentified_M_LC decimal(20,10),
			OpportunitySubmitted_M_LC decimal(20,10),
			ExpectedOfferFromOEM_M_LC decimal(20,10),
			[AgreementNegotiated&ApprovedByFinance_M_LC] decimal(20,10),
			AgreementNegotiatedFor_SIP_M_LC decimal(20,10),
			InvoicedForFinance_M_LC decimal(20,10),
			InvoicedForSIP_M_LC decimal(20,10),
			[Date] nvarchar(80),
			BalanceInLC decimal(20, 10)
		)

	Insert Into #TempRAW_FILE
		Select
			Source.[Claim/PricingAction_ID],
			Source.[Sales Director],
			Source.[Lead Negotiator],
			Source.[Strategic Key Account Manager],
			Source.[Key Account Manager],
			Source.[Customer_ID],
			r.CountryId,
			Source.[Claim/PricingActionCategory],
			Source.[Status],
			Case
				When Source.TimePeriod like 'FY %' Then datefromparts(Cast(Right(TimePeriod,4) As int),12,31)
				When Source.TimePeriod like '% Q1' Then datefromparts(Cast(Left(TimePeriod,4) As int),03,31)
				When Source.TimePeriod like '% Q2' Then datefromparts(Cast(Left(TimePeriod,4) As int),06,30)
				When Source.TimePeriod like '% Q3' Then datefromparts(Cast(Left(TimePeriod,4) As int),09,30)
				When Source.TimePeriod like '% Q4' Then datefromparts(Cast(Left(TimePeriod,4) As int),12,31)
				Else Null
			End,
			Source.SelectedCurrency,
			Source.[Budget_M_LC],
			Source.[Actual/ForecastedDamage_M_LC],
			Source.OpportunityIdentified_M_LC,
			Source.OpportunitySubmitted_M_LC,
			Source.ExpectedOfferFromOEM_M_LC,
			Source.[AgreementNegotiated&ApprovedByFinance_M_LC],
			Source.AgreementNegotiatedFor_SIP_M_LC,
			Source.InvoicedForFinance_M_LC,
			Source.InvoicedForSIP_M_LC,
			plf.[Date],
			plf.BalanceInLC

	From RAW_FILE as Source
		Left join JM_Regions as r on Source.Country = r.CountryName and Source.Region = r.Region
		Left join JM_ClaimsPLFinanceTracking as plf on Source.[Claim/PricingAction_ID] = plf.ClaimId;

	--Select * From #TempRAW_FILE Where ClaimID = 'struss Group1'

	With Cte_TempRAW_FILE 
	As 
		(
		Select
			*,
			Row_Number() Over (Partition by ClaimId Order by [Date] desc) as rn
        From 
			#TempRAW_FILE
		)
	--Select * From Cte_TempRAW_FILE Where rn = 1
			
	Merge JM_Claims as Target
	Using (Select * From Cte_TempRAW_FILE Where rn = 1) as Source
	On Target.ClaimId = Source.ClaimId

	When NOT Matched by Target Then
		Insert 
			(
			ClaimID,
			Sales_Director,
			Lead_Negotiator,
			Strategic_Key_Account_Manager,
			Key_Account_Manager,
			CustomerId,
			CountryId,
			[Claim/Pricing_Action_Category],
			[Status],
			Time_Period
			)
		Values
			(
			Source.ClaimID,
			Source.Sales_Director,
			Source.Lead_Negotiator,
			Source.Strategic_Key_Account_Manager,
			Source.Key_Account_Manager,
			Source.CustomerId,
			Source.CountryId,
			Source.[Claim/Pricing_Action_Category],
			Source.[Status],
			Source.Time_Period
			)

	When Matched Then 
		Update Set
			--Target.ClaimID = Source.ClaimID,
			Target.Sales_Director = Source.Sales_Director,
			Target.Lead_Negotiator = Source.Lead_Negotiator,
			Target.Strategic_Key_Account_Manager = Source.Strategic_Key_Account_Manager,
			Target.Key_Account_Manager = Source.Key_Account_Manager,
			Target.CustomerId = Source.CustomerID,
			Target.CountryId = Source.CountryID,
			Target.[Claim/Pricing_Action_Category] = Source.[Claim/Pricing_Action_Category],
			Target.[Status] = Source.[Status],
			Target.Time_Period = Source.Time_Period

	When NOT Matched by Source Then
		Delete

	Output $action,
		Deleted.ClaimID,
		Deleted.Sales_Director,
		Deleted.Lead_Negotiator,
		Deleted.Strategic_Key_Account_Manager,
		Deleted.Key_Account_Manager,
		Deleted.CustomerId,
		Deleted.CountryId,
		Deleted.[Claim/Pricing_Action_Category],
		Deleted.[Status],
		Deleted.Time_Period,
		Inserted.ClaimID,
		Inserted.Sales_Director,
		Inserted.Lead_Negotiator,
		Inserted.Strategic_Key_Account_Manager,
		Inserted.Key_Account_Manager,
		Inserted.CustomerId,
		Inserted.CountryId,
		Inserted.[Claim/Pricing_Action_Category],
		Inserted.[Status],
		Inserted.Time_Period;

	With Cte_TempRAW_FILE 
	As 
		(
		Select 
			*,
			Row_Number() Over (Partition by ClaimId Order by [Date] desc) as rn
        FROM 
			#TempRAW_FILE
		)
	--Select * From Cte_TempRAW_FILE Where rn = 1
  	
	Merge JM_ClaimDetails as Target
	Using (Select * From Cte_TempRAW_FILE Where rn = 1) as Source
	On Target.ClaimId = Source.ClaimId

	When NOT Matched by Target Then
		Insert 
			(
			ClaimID,
			SelectedCurrency,
			Budget_M_LC,
			[Actual/ForecastedDamage_M_LC],
			OpportunityIdentified_M_LC,
			OpportunitySubmitted_M_LC,
			ExpectedOfferFromOEM_M_LC,
			[AgreementNegotiated&ApprovedByFnance_M_LC],
			AgreementNegotiatedForSIP_M_LC,
			InvoicedForFinance_M_LC,
			InvoicedForSIP_M_LC
			)
		Values
			(
			Source.ClaimID,
			Source.SelectedCurrency,
			Source.Budget_M_LC,
			Source.[Actual/ForecastedDamage_M_LC],
			Source.OpportunityIdentified_M_LC,
			Source.OpportunitySubmitted_M_LC,
			Source.ExpectedOfferFromOEM_M_LC,
			Source.[AgreementNegotiated&ApprovedByFinance_M_LC],
			Source.AgreementNegotiatedFor_SIP_M_LC,
			Source.InvoicedForFinance_M_LC,
			Source.InvoicedForSIP_M_LC
			)

	When Matched Then 
		Update Set
			--Target.ClaimID = Source.ClaimID,
			Target.SelectedCurrency = Source.SelectedCurrency,
			Target.Budget_M_LC = Source.Budget_M_LC,
			Target.[Actual/ForecastedDamage_M_LC] = Source.[Actual/ForecastedDamage_M_LC],
			Target.OpportunityIdentified_M_LC = Source.OpportunityIdentified_M_LC,
			Target.OpportunitySubmitted_M_LC = Source.OpportunitySubmitted_M_LC,
			Target.ExpectedOfferFromOEM_M_LC = Source.ExpectedOfferFromOEM_M_LC,
			Target.[AgreementNegotiated&ApprovedByFnance_M_LC] = Source.[AgreementNegotiated&ApprovedByFinance_M_LC],
			Target.AgreementNegotiatedForSIP_M_LC = Source.AgreementNegotiatedFor_SIP_M_LC,
			Target.InvoicedForFinance_M_LC = Source.InvoicedForFinance_M_LC,
			Target.InvoicedForSIP_M_LC = Source.InvoicedForSIP_M_LC

	When NOT Matched by Source Then
		Delete

	Output $action,
		Deleted.ClaimID,
		Deleted.SelectedCurrency,
		Deleted.Budget_M_LC,
		Deleted.[Actual/ForecastedDamage_M_LC],
		Deleted.OpportunityIdentified_M_LC,
		Deleted.OpportunitySubmitted_M_LC,
		Deleted.ExpectedOfferFromOEM_M_LC,
		Deleted.[AgreementNegotiated&ApprovedByFnance_M_LC],
		Deleted.AgreementNegotiatedForSIP_M_LC,
		Deleted.InvoicedForFinance_M_LC,
		Deleted.InvoicedForSIP_M_LC,
		Inserted.ClaimID,
		Inserted.SelectedCurrency,
		Inserted.Budget_M_LC,
		Inserted.[Actual/ForecastedDamage_M_LC],
		Inserted.OpportunityIdentified_M_LC,
		Inserted.OpportunitySubmitted_M_LC,
		Inserted.ExpectedOfferFromOEM_M_LC,
		Inserted.[AgreementNegotiated&ApprovedByFnance_M_LC],
		Inserted.AgreementNegotiatedForSIP_M_LC,
		Inserted.InvoicedForFinance_M_LC,
		Inserted.InvoicedForSIP_M_LC;

	
	Merge JM_ClaimsPLFinanceTracking as Target
	Using #TempRAW_FILE as Source
	On Target.ClaimId = Source.ClaimId And Target.[Date] = Source.[Date]
	
	When NOT Matched by Target Then
		Insert 
			(
			ClaimID,
			[Date],
			BalanceInLC
			)
		Values
			(
			Source.ClaimID,
			Source.[Date],
			Source.BalanceInLC
			)

	When Matched Then 
		Update Set
			--Target.ClaimID = Source.ClaimID,
			--Target.[Date] = Source.[Date],
			Target.BalanceInLC = Source.BalanceInLC

	When NOT Matched by Source Then
		Delete
	
	Output $action,
		Deleted.ClaimID,
		Deleted.[Date],
		Deleted.BalanceInLC,
		Inserted.ClaimID,
		Inserted.[Date],
		Inserted.BalanceInLC;
End;

Exec Load_JM_InsUpdDelTool

Select * From JM_Claims
Select * From JM_ClaimDetails
Select * From JM_ClaimsPLFinanceTracking

--****** Testing the solution ******--

	Select * From RAW_FILE Where [Claim/PricingAction_ID] = 'struss Group1'

	Update RAW_FILE
	Set [Key Account Manager] = 'NULL'
	Where [Claim/PricingAction_ID] = 'struss Group1'

	Update RAW_FILE
	Set SelectedCurrency = 'GBP'
	Where [Claim/PricingAction_ID] = 'struss Group1'

	Update RAW_FILE
	Set [P&L_2024-04] = 0.5
	Where [Claim/PricingAction_ID] = 'struss Group1'

	Exec Load_JM_InsUpdDelTool
	
	Select * From JM_Claims Where ClaimId = 'struss Group1'
	Select * From JM_ClaimDetails Where ClaimId = 'struss Group1'
	Select * From JM_ClaimsPLFinanceTracking Where ClaimId = 'struss Group1'


/*
11.	JM_ReportingTool
*/

/*
11.1. 
COMMENT: JM_ReportingTool for Ratio based on BalanceInGBP
This Procedure shows the ratio of the Balance in GBP in each Status per Time Period, but also the ratio of the Balance in GBP
in each Time Period per Status.
I tried varieties, with parameters, without parameters... but I liked this execution of this procedure the best.
*/

If object_id ('Pr_Ratio','P') is not null
Drop Procedure Pr_Ratio

Create or Alter Procedure Pr_Ratio 
--@Status nvarchar(50) = Null, 
--@Time_Period nvarchar(50) = Null

As
Begin

-->>>> % of TimePeriod per Status based on BalanceInGBP <<<<-- 	
	Select
		*
	From
	(
		Select Distinct
			Case
				When c.Time_Period = '2025-12-31' Then 'FY 2025'
				When c.Time_Period = '2025-03-31' Then '2025 Q1'
				When c.Time_Period = '2024-09-30' Then '2024 Q3'
				When c.Time_Period = '2024-06-30' Then '2024 Q2'
				When c.Time_Period = '2024-12-31' Then '2024 Q4'
				Else 'Something is wrong'
			End as [Time Period],
			c.[Status],
			--IsNull(plf.BalanceInGBP,0) as [Balance In GBP],
			--Sum(plf.BalanceInGBP) Over (Partition by c.Status) as SumStatus,
			--Sum(plf.BalanceInGBP) Over (Partition by c.Time_Period, c.Status) as SumTimePeriodPerStatus,
			(
				IsNull(Sum(plf.BalanceInGBP) Over (Partition by c.Time_Period, c.Status) / 
				Nullif(Sum(plf.BalanceInGBP) Over (Partition by c.Status),0) * 100,0) 
			) as [% TimePeriod / Status]
		From
		JM_Claims as c 
		Left Join JM_ViewClaimsPLFinanceTrackingGBP as plf on c.ClaimID = plf.ClaimId
		--Where (@Status is Null or c.[Status] = @Status) and (@Time_Period is Null or c.Time_Period = @Time_Period)
	) as Test_1
	Order by [Status],[Time Period]

-->>>> % of Status per Time_Period based on BalanceInGBP <<<<-- 
	
	Select
		*
	From
	(
		Select Distinct
			c.[Status],
			Case
				When c.Time_Period = '2025-12-31' Then 'FY 2025'
				When c.Time_Period = '2025-03-31' Then '2025 Q1'
				When c.Time_Period = '2024-09-30' Then '2024 Q3'
				When c.Time_Period = '2024-06-30' Then '2024 Q2'
				When c.Time_Period = '2024-12-31' Then '2024 Q4'
				Else 'Something is wrong'
			End as [Time Period],
			--plf.BalanceInGBP as [Balance in GBP],
			--Sum(plf.BalanceInGBP) Over (Partition by c.Status, c.Time_Period) as SumStatusPerTimePeriod,
			--Sum(plf.BalanceInGBP) Over (Partition by c.Time_Period) as SumTimePeriod,
			(
				IsNull(Sum(plf.BalanceInGBP) Over (Partition by c.Status, c.Time_Period) / 
				Sum(plf.BalanceInGBP) Over (Partition by c.Time_Period) * 100,0) 
			) as [% Status / TimePeriod]
		From
		JM_Claims as c 
		Left Join JM_ViewClaimsPLFinanceTrackingGBP as plf on c.ClaimID = plf.ClaimId
		--Where (@Status is Null or c.[Status] = @Status) and (@Time_Period is Null or c.Time_Period = @Time_Period)
	) as Test_2
	Order by [Time Period],[Status]

End;

Exec Pr_Ratio 
--@Status = 'IL 5', 
--@Time_Period = '2025-12-31'


/*
11.2.
COMMENT: JM_ReportingTool for Ratio based on Invoiced and Opportunity
This Procedure shows the ratio of the Invoiced Ammount vs Opportunity based on Customer, Time Period and Customer and Time Period
*/

If object_id ('Pr_Ratio_Invoiced_vs_Opportunity','P') is not null
Drop Procedure Pr_Ratio_Invoiced_vs_Opportunity

Create or Alter Procedure Pr_Ratio_Invoiced_vs_Opportunity @CustomerId int, @Time_Period date
As
Begin

-->>>> % of Invoiced per Opportunity based on Customer <<<<-- 	

	Select distinct
		c.CustomerId,
		--c.Time_Period,
		--cd.OpportunityIdentified_M_LC,
		--cd.InvoicedForFinance_M_LC,
		Sum(cd.InvoicedForFinance_M_LC) Over (Partition by c.CustomerId) as SumInvoicedPerCustomer,
		Sum(cd.OpportunityIdentified_M_LC) Over (Partition by c.CustomerId) as SumOpportunityPerCustomer,
		(
			Sum(cd.InvoicedForFinance_M_LC) Over (Partition by c.CustomerId) / 
			NullIf(Sum(cd.OpportunityIdentified_M_LC) Over (Partition by c.CustomerId),0) 
			* 100 
		) as [% Amount Invoiced Per Customer]
	From JM_Claims as c
	Left Join JM_ClaimDetails as cd on c.ClaimId = cd.ClaimId
	Where CustomerId = @CustomerId;

-->>>> % of Invoiced per Opportunity based on Time Period <<<<-- 	

	Select distinct
		c.Time_Period,
		--c.CustomerId,
		--cd.OpportunityIdentified_M_LC,
		--cd.InvoicedForFinance_M_LC,
		Sum(cd.InvoicedForFinance_M_LC) Over (Partition by c.Time_Period) as SumInvoicedTimePeriod,
		Sum(cd.OpportunityIdentified_M_LC) Over (Partition by c.Time_Period) as SumOpportunityTimePeriod,
		(
			Sum(cd.InvoicedForFinance_M_LC) Over (Partition by c.Time_Period) / 
			NullIf (Sum(cd.OpportunityIdentified_M_LC) Over (Partition by c.Time_Period),0)
			* 100 
		) as [% Amount Invoiced Per Period]
	From JM_Claims as c
	Left Join JM_ClaimDetails as cd on c.ClaimId = cd.ClaimId
	Where Time_Period = @Time_Period;

-->>>> % of Invoiced per Opportunity based on Customer and Time Period <<<<-- 	

	Select distinct
		c.CustomerId,
		c.Time_Period,
		--cd.OpportunityIdentified_M_LC,
		--cd.InvoicedForFinance_M_LC,
		Sum(cd.InvoicedForFinance_M_LC) Over (Partition by c.CustomerId, c.Time_Period) as SumInvoicedCustomer_Period,
		Sum(cd.OpportunityIdentified_M_LC) Over (Partition by c.CustomerId, c.Time_Period) as SumOpportunityCustomer_Period,
		(
			Sum(cd.InvoicedForFinance_M_LC) Over (Partition by c.CustomerId, c.Time_Period) / 
			NullIf (Sum(cd.OpportunityIdentified_M_LC) Over (Partition by c.CustomerId, c.Time_Period),0)
			* 100
		) as [% Amount Invoiced Per Customer & Period]
	From JM_Claims as c
	Left Join JM_ClaimDetails as cd on c.ClaimId = cd.ClaimId
	Where CustomerId = @CustomerId and Time_Period = @Time_Period;

End;

--Select CustomerId, Time_Period from JM_Claims

Exec Pr_Ratio_Invoiced_vs_Opportunity @CustomerId = 80000155, @Time_Period = '2024-06-30'


/*
11.3.
COMMENT: JM_ReportingTool for Ratio Claim Statuses against Customers and Countries 
This Procedure shows the ratio of the Opportunity Identified per Claim Status but also per Customers and Countries 
*/

If object_id ('Pr_Ratio_Opportunity','P') is not null
Drop Procedure Pr_Ratio_Opportunity

Create or Alter Procedure Pr_Ratio_Opportunity 
@Status nvarchar(50) = Null,
@CustomerId int = Null,
@CountryId int = Null

As
Begin

-->>>> Opportunity per Status <<<<<--

	Select distinct
		c.Status, 
		--c.CustomerId, 
		--c.CountryId,
		--cd.OpportunityIdentified_M_LC,
		Sum(cd.OpportunityIdentified_M_LC) Over (Partition by c.Status) as OpportunityPerStatus,
		Sum(cd.OpportunityIdentified_M_LC) Over () as OpportunityPerAllStatuses,
		IsNull (
			Sum(cd.OpportunityIdentified_M_LC) Over(Partition by c.Status) / 
			NullIf (Sum(cd.OpportunityIdentified_M_LC) Over(),0) * 100,0 
		) as [% Opportunity Per Status]
	From JM_Claims as c
	left Join JM_ClaimDetails as cd on c.ClaimId = cd.ClaimId;
	
-->>>> Opportunity per Customer and Status <<<<<--
	
	With CTE_OpportunityPerStatus as 
	(
		Select distinct
			c.ClaimId,
			--c.CustomerId,
			--c.CountryId,
			c.[Status],
			--IsNull(cd.OpportunityIdentified_M_LC,0) as OpportunityIdentified_M_LC,
			Sum(cd.OpportunityIdentified_M_LC) Over (Partition by c.Status) as OpportunityPerStatus
	From JM_Claims as c
	Left Join JM_ClaimDetails as cd on c.ClaimId = cd.ClaimId
	)
	
	Select distinct
		c.CustomerId,
		c.Status, 
		--c.CountryId,
		--IsNull(cd.OpportunityIdentified_M_LC,0) as OpportunityIdentified_M_LC,
		IsNull (Sum(cd.OpportunityIdentified_M_LC) Over (Partition by c.CustomerId, c.Status),0) as OpportunityPerCustomerStatus,
		ops.OpportunityPerStatus,
		--Sum(cd.OpportunityIdentified_M_LC) Over (Partition by c.Status) as OpportunityPerStatus,
		IsNull (
			Sum(cd.OpportunityIdentified_M_LC) Over (Partition by c.CustomerId,c.Status) / 
			NullIf (ops.OpportunityPerStatus,0) * 100,0
		) as [% Opportunity Per Customer Per Status]
	From JM_Claims as c
	left Join JM_ClaimDetails as cd on c.ClaimId = cd.ClaimId
	Left Join CTE_OpportunityPerStatus as ops on cd.ClaimId = ops.ClaimId
	Where (@Status is NUll or c.Status = @Status) and (@CustomerId is NUll or c.CustomerId = @CustomerId)
	Order by [Status];

-->>>> Opportunity per Country and Status <<<<<--

	With CTE_OpportunityPerStatus as 
	(
		Select distinct
			c.ClaimId,
			--c.CustomerId,
			--c.CountryId,
			c.[Status],
			--IsNull(cd.OpportunityIdentified_M_LC,0) as OpportunityIdentified_M_LC,
			Sum(cd.OpportunityIdentified_M_LC) Over (Partition by c.Status) as OpportunityPerStatus
	From JM_Claims as c
	Left Join JM_ClaimDetails as cd on c.ClaimId = cd.ClaimId
	)
	Select distinct
		c.CountryId,
		c.Status, 
		--c.CustomerId,
		--IsNull(cd.OpportunityIdentified_M_LC,0) as OpportunityIdentified_M_LC,
		IsNull (Sum(cd.OpportunityIdentified_M_LC) Over (Partition by c.CountryId, c.Status),0) as OpportunityPerCountryStatus,
		ops.OpportunityPerStatus,
		IsNull (
			Sum(cd.OpportunityIdentified_M_LC) Over (Partition by c.CountryId, c.Status) / 
			NullIf (ops.OpportunityPerStatus,0) * 100,0
		) as [% Opportunity Per Country Per Status]
	From JM_Claims as c
	left Join JM_ClaimDetails as cd on c.ClaimId = cd.ClaimId
	Left Join CTE_OpportunityPerStatus as ops on cd.ClaimId = ops.ClaimId
	Where (@Status is NUll or c.Status = @Status) and (@CountryId is NUll or c.CountryId = @CountryId)
	Order by [Status];
End;

Exec Pr_Ratio_Opportunity
	@Status = 'IL 5',
	@CustomerId = 80000155,
	@CountryId = 10
