using Microsoft.AspNetCore.Mvc;
using OfficeOpenXml;
using System.Reflection;
using WebApplication3.Models;

namespace WebApplication3.Controllers
{
    public class EmployeeInfoController : Controller
    {
        public async Task<IActionResult> ExportToExcel()
        {
            List<Employee> employees = new List<Employee>
{
    new Employee
    {
        EmployeeId = 1,
        FirstName = "John",
        LastName = "Doe",
        Email = "john.doe@example.com"
    },
    new Employee
    {
        EmployeeId = 2,
        FirstName = "Jane",
        LastName = "Smith",
        Email = "jane.smith@example.com"
    },
    new Employee
    {
        EmployeeId = 3,
        FirstName = "Michael",
        LastName = "Johnson",
        Email = "michael.johnson@example.com"
    },
    new Employee
    {
        EmployeeId = 4,
        FirstName = "Emily",
        LastName = "Brown",
        Email = "emily.brown@example.com"
    },
    new Employee
    {
        EmployeeId = 5,
        FirstName = "David",
        LastName = "Wilson",
        Email = "david.wilson@example.com"
    }
};

            ExcelPackage.License.SetNonCommercialPersonal("Divyesh");



            using (var package = new ExcelPackage())
            {
                var worksheet = package.Workbook.Worksheets.Add("Employees");

                PropertyInfo[] properties = typeof(Employee).GetProperties();

                // Write headers
                for (int col = 0; col < properties.Length; col++)
                {
                    worksheet.Cells[1, col + 1].Value = properties[col].Name;
                }

                // Write data
                int row = 2;

                foreach (var employee in employees)
                {
                    for (int col = 0; col < properties.Length; col++)
                    {
                        object? value = properties[col].GetValue(employee);
                        worksheet.Cells[row, col + 1].Value = value;
                    }

                    row++;
                }

                worksheet.Cells[worksheet.Dimension.Address].AutoFitColumns();

                // Convert the package to a byte array
                var fileBytes = package.GetAsByteArray();

                // Return the Excel file for download
                // 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' is the MIME type for Excel files
                return File(
                    fileBytes, //Excel File data in Byte Array
                    "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", //Excel Sheet Mime Type
                    "Employees.xlsx" //File Name
                );


            }


            return View();
        }


        
        public async Task<IActionResult> Import()
        {
            return View();  
        }

        [HttpPost]
       
        public async Task<IActionResult> Import(ProductImportViewModel model)
        {
            ExcelPackage.License.SetNonCommercialPersonal("Divyesh");
            int successCount = 0;
            var importResults = new List<Employee>();

            using (var stream = new MemoryStream())
            {
                await model.FileUpload.CopyToAsync(stream);
                using (var package = new ExcelPackage(stream))
                {
                    var worksheet = package.Workbook.Worksheets.FirstOrDefault();
                    if (worksheet == null)
                    {
                        ModelState.AddModelError("", "No worksheet found in Excel file.");
                        return View(model);
                    }

                    int rowCount = worksheet.Dimension.Rows;
                    // Loop from row 2 (assuming row 1 contains headers)
                    for (int row = 2; row <= rowCount; row++)
                    {
                        // Expected columns:
                        // 1: Product Name, 2: Description, 3: Price, 4: Quantity,
                        // 5: Category Name, 6: Supplier Name, 7: Supplier Email, 8: Supplier Phone,
                        // 9: Brand, 10: Discount Percentage, 11: IsActive
                        string id = worksheet.Cells[row, 1].Text.Trim();
                        string firstname = worksheet.Cells[row, 2].Text.Trim();
                        string lastname = worksheet.Cells[row, 3].Text.Trim();
                        string email = worksheet.Cells[row, 4].Text.Trim();

                        // Skip rows with an empty product name.

                        var importResult = new Employee {
                        Email = email,
                        FirstName = firstname,
                        LastName = lastname,
                        EmployeeId = Convert.ToInt32(id)
                        
                        };

                        importResults.Add(importResult);
                       // return View(model);
                    }
                }
            }
        
            return View(model); 
        }
    }
}
