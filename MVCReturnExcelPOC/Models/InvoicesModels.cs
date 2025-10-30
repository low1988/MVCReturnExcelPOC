using System;
using System.Collections.Generic;

namespace MVCReturnExcelPOC.Models
{
    // DTO for CSV data storage
    public class InvoicesDto
    {
        public int Id { get; set; }
        public string InvoicesJson { get; set; }
    }

    // Detailed DTO matching CSV structure
    public class InvoicesDetail
    {
        public string Bank { get; set; }
        public string BSB { get; set; }
        public string BankACNbr { get; set; }
        public string BankACName { get; set; }
        public string FeeDescription { get; set; }
        public string HoldingsToChargeOn { get; set; }
        public string ClassesSelected { get; set; }
        public decimal BalanceUsedForCalculation { get; set; }
        public decimal InvoiceAmount { get; set; }
        public decimal GST { get; set; }
        public decimal TotalAmount { get; set; }
        public string PaymentMethod { get; set; }
        public string Adviser { get; set; }
        public string Team { get; set; }
        public string InvoiceNbr { get; set; }
        public string PortfolioCode { get; set; }
        public string PortfolioName { get; set; }
        public DateTime InvoiceDate { get; set; }
    }
}
