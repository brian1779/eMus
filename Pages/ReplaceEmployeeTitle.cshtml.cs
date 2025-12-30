using Microsoft.AspNetCore.Mvc;
using Microsoft.AspNetCore.Mvc.RazorPages;

namespace ESHApp.Pages;

public class ReplaceEmployeeTitle : PageModel
{
    private readonly IWebHostEnvironment _env;

    public ReplaceEmployeeTitle(IWebHostEnvironment env)
    {
        _env = env;
    }

    [BindProperty]
    public IFormFile UploadedFile { get; set; }

    public string? Message { get; set; }

    public async Task<IActionResult> OnPostAsync()
    {
        if (UploadedFile == null || UploadedFile.Length == 0)
        {
            Message = "No file uploaded.";
            return Page();
        }

        // Only allow .xlsx
        var ext = Path.GetExtension(UploadedFile.FileName).ToLower();
        if (ext != ".xlsx")
        {
            Message = "Only .xlsx files are allowed.";
            return Page();
        }

        // Exact target file
        var targetPath = Path.Combine(
            _env.ContentRootPath,
            "Data",
            "EmployeeTitle.xlsx"
        );

        // Replace the file
        using var stream = new FileStream(targetPath, FileMode.Create);
        await UploadedFile.CopyToAsync(stream);

        Message = "EmployeeTitle.xlsx was replaced successfully.";
        return Page();
    }
}