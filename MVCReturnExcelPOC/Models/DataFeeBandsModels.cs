using System.Collections.Generic;

namespace MVCReturnExcelPOC.Models
{
    // DTO for CSV data storage
    public class DataFeeBandsDto
    {
        public int Id { get; set; }
        public string DataFeebandsJson { get; set; }
    }

    // Detailed DTO matching CSV structure
    public class DataFeeBandsDetail
    {
        public string PortfolioId { get; set; }
        public string PortfolioName { get; set; }
        public string PortfolioShortName { get; set; }
        public string ConsType { get; set; }
        public string Status { get; set; }
        public string BillingStartDate { get; set; }
        public string BillingEndDate { get; set; }
        public string FeeId { get; set; }
        public string FeeCode { get; set; }
        public string Description { get; set; }
        public string FeeTypeDesc { get; set; }
        public string MinAmount { get; set; }
        public string MaxAmount { get; set; }
        public string Bands { get; set; }
        public string FeeTierId { get; set; }
        public string FromBalance { get; set; }
        public string FeePercent { get; set; }
        public string FeeTable { get; set; }
        public string InvoiceNarration { get; set; }
        public string FeeVersion { get; set; }
        public string OnceOnlyFee { get; set; }
        public string ProRata { get; set; }
        public string FeeType { get; set; }
        public string ChangeUser { get; set; }
        public string ChangeDate { get; set; }
        public string GstType { get; set; }
        public string DirectDebitNarration { get; set; }
        public string ExcludeOrInclude { get; set; }
        public string UseSecurityExclusions { get; set; }
        public string Cash { get; set; }
        public string AusShares { get; set; }
        public string InternationalShares { get; set; }
        public string ManagedFund { get; set; }
        public string ListedProperty { get; set; }
        public string DirectProperty { get; set; }
        public string AustralianFI { get; set; }
        public string InternationalFI { get; set; }
        public string TermDeposits { get; set; }
        public string BankBills { get; set; }
        public string Options { get; set; }
        public string Shorts { get; set; }
        public string Other { get; set; }
        public string Loans { get; set; }
        public string TypeASXListed { get; set; }
        public string TypeUnlisted { get; set; }
        public string TypePersonal { get; set; }
        public string TypeService { get; set; }
        public string TypeOch { get; set; }
        public string TypeUnknown { get; set; }
        public string TypeWorldLink { get; set; }
        public string ManagedFundAsAsset { get; set; }
        public string DateCreated { get; set; }
        public string CreatedBy { get; set; }
        public string IncludeTDAccrInt { get; set; }
        public string IncludeBillAccrInt { get; set; }
        public string FamilyGroupAggregation { get; set; }
        public string OperatorServiceId { get; set; }
        public string OriginatingServiceId { get; set; }
    }
}
