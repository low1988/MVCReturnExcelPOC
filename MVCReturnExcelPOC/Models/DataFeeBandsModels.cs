using System;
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
        public DateTime BillingStartDate { get; set; }
        public DateTime BillingEndDate { get; set; }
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
        public bool OnceOnlyFee { get; set; }
        public bool ProRata { get; set; }
        public string FeeType { get; set; }
        public string ChangeUser { get; set; }
        public string ChangeDate { get; set; }
        public string GstType { get; set; }
        public string DirectDebitNarration { get; set; }
        public string ExcludeOrInclude { get; set; }
        public bool UseSecurityExclusions { get; set; }
        public bool Cash { get; set; }
        public bool AusShares { get; set; }
        public bool InternationalShares { get; set; }
        public bool ManagedFund { get; set; }
        public bool ListedProperty { get; set; }
        public bool DirectProperty { get; set; }
        public bool AustralianFI { get; set; }
        public bool InternationalFI { get; set; }
        public bool TermDeposits { get; set; }
        public bool BankBills { get; set; }
        public bool Options { get; set; }
        public bool Shorts { get; set; }
        public bool Other { get; set; }
        public bool Loans { get; set; }
        public bool TypeASXListed { get; set; }
        public bool TypeUnlisted { get; set; }
        public bool TypePersonal { get; set; }
        public bool TypeService { get; set; }
        public bool TypeOch { get; set; }
        public bool TypeUnknown { get; set; }
        public bool TypeWorldLink { get; set; }
        public bool ManagedFundAsAsset { get; set; }
        public DateTime DateCreated { get; set; }
        public string CreatedBy { get; set; }
        public bool IncludeTDAccrInt { get; set; }
        public bool IncludeBillAccrInt { get; set; }
        public bool FamilyGroupAggregation { get; set; }
        public string OperatorServiceId { get; set; }
        public string OriginatingServiceId { get; set; }
    }
}
