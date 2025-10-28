using System;
using System.Collections.Generic;
using System.ComponentModel.DataAnnotations;

namespace MVCReturnExcelPOC.Models
{
    public class ExcelDataModel
    {
        [Required(ErrorMessage = "Name is required")]
        [StringLength(100, ErrorMessage = "Name cannot exceed 100 characters")]
        public string Name { get; set; }

        [Required(ErrorMessage = "Email is required")]
        [EmailAddress(ErrorMessage = "Invalid email format")]
        public string Email { get; set; }

        [Required(ErrorMessage = "Age is required")]
        [Range(18, 100, ErrorMessage = "Age must be between 18 and 100")]
        public int? Age { get; set; }

        [Required(ErrorMessage = "Department is required")]
        [StringLength(50, ErrorMessage = "Department cannot exceed 50 characters")]
        public string Department { get; set; }

        public string ValidationError { get; set; }
        public int RowNumber { get; set; }
    }

    public class ExcelUploadResult
    {
        public bool Success { get; set; }
        public string Message { get; set; }
        public List<ExcelDataModel> ValidData { get; set; }
        public List<ExcelDataModel> InvalidData { get; set; }
        public string ErrorFileUrl { get; set; }
        public string ErrorFileName { get; set; }
        public bool HasErrors { get; set; }
    }
}
