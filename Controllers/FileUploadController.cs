using FileUploadsTuto.Model;
using Microsoft.AspNetCore.Http;
using Microsoft.AspNetCore.Mvc;
using Spire.Xls;
using System;
using System.ComponentModel;
using System.Data;
using System.Diagnostics;
using System.Text;

namespace FileUploadsTuto.Controllers
{
    [Route("api/[controller]")]
    [ApiController]
    public class FileUploadController : ControllerBase
    {
        public string columnName;
        public object rows;

        [HttpPost("UploadFiles")]
        public async Task<IActionResult> UploadFile(IFormFile file) {

            try
            {
                string uploadPath = Path.Combine(Directory.GetCurrentDirectory(), "wwwroot", "uploads");
                if (!Directory.Exists(uploadPath))
                { //here the directory class is used to work with the directory
                    Directory.CreateDirectory(uploadPath);
                }



          //foreach (var formFile in files)
                //{
                //    if (formFile.Length > 0)
                //    {
                //        var filePath = Path.Combine(uploadPath, formFile.FileName);
                //        using (var stream = System.IO.File.Create(filePath))
                //        {
                //            await formFile.CopyToAsync(stream);
                //        }
                //    }
                //}
                var filePath = Path.Combine(uploadPath, file.FileName);
                using (var stream = System.IO.File.Create(filePath))
                {
                    await file.CopyToAsync(stream);
                }

                 //   File.Create opens the file and returns stream(a FileStream) with a write position at the start of the file.
                 //CopyToAsync repeatedly reads a chunk of bytes from formFile(the upload) into memory, then writes that chunk into stream.
                 //It repeats until the uploaded file is fully copied.
                 //await makes the method wait here asynchronously until the copy completes.
                 //When the using block ends, stream.Dispose() runs, which flushes remaining buffers and closes the file so other processes can access it.

                return Ok(file.FileName);
            }
            catch (Exception ex) {
                return BadRequest(ex.Message);
            }
        }

        [HttpPost("UpdloadExcel")]
        public async Task<IActionResult> UploadExcel(IFormFile ExcelFile) {

            try
            {
                var filePath = Path.Combine(Directory.GetCurrentDirectory(), "wwwroot", "ExcelUploads");
                if (!Directory.Exists(filePath))
                {
                    Directory.CreateDirectory(filePath);
                }

                var fileUploadPath = Path.Combine(filePath, ExcelFile.FileName);
                using (var fileStream = System.IO.File.Create(fileUploadPath))
                {
                    ExcelFile.CopyToAsync(fileStream);
                }

                //This creates a Workbook object from the specified Excel file, which you can then use to access individual worksheets.
                Workbook workbook = new Workbook();
                var excelfilePath = Path.Combine(Directory.GetCurrentDirectory(), "wwwroot", "ExcelUploads", ExcelFile.FileName);
                //It tells the program to open and load an existing Excel file from disk into memory. "Open the Excel file located at the path given by ExcelFile.FileName, and load all its sheets, data, and formatting into the workbook object."
                workbook.LoadFromFile(excelfilePath); //getted the path where excel directory is located

                Worksheet sheet = workbook.Worksheets[0]; // workbook.Worksheets → gives access to all worksheets (tabs) inside the Excel file. [0] → means you are selecting the first sheet (index starts from 0).
                //This line converts the Excel data into a C# DataTable (a table structure used in .NET to store rows and columns of data).
                //sheet.AllocatedRange Refers to the used range of cells in the worksheet —
                // i.e., all cells that actually contain data. If your sheet has data in cells A1 to C10, then AllocatedRange = A1:C10.
                //this second parameter said to be true that first row should be used as column headers in data table
                DataTable dataTable = sheet.ExportDataTable(sheet.AllocatedRange, true); //  So this ensures you only export the area that contains actual data, not the entire Excel sheet.

                foreach (DataColumn cols in dataTable.Columns) {
                    this.columnName = cols.ColumnName;
                    Console.WriteLine("data table cols is:", cols.ColumnName);
                }

                foreach (DataRow row in dataTable.Rows) {
                    foreach (var item in row.ItemArray)
                    { // dataTable.Rows gives you all the rows inside the DataTable (one row = one line of data from Excel).
                        this.rows = item;
                        Console.WriteLine("data table rows is:", item);
                    }
                }

                return Ok(new
                {
                    Columns = this.columnName,
                    Row = this.rows,
                    RowCount = dataTable.Rows.Count,
                });
            } catch (Exception ex) {
                return BadRequest(ex.Message);
            }
        }
    }
}
