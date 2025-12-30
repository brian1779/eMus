using System.ComponentModel.DataAnnotations;
using System.Security.Claims;
using DocumentFormat.OpenXml.Math;
using ESHApp.Models;
using Microsoft.AspNetCore.Authentication;
using Microsoft.AspNetCore.Authentication.Cookies;
using Microsoft.AspNetCore.Mvc;
using Microsoft.AspNetCore.Mvc.RazorPages;
using Microsoft.Extensions.Options;
//using BCryptNet = BCrypt.Net.BCrypt;

namespace ESHApp.Pages;

public class LoginModel : PageModel
{
    private readonly IOptionsMonitor<AuthOptions> _auth; // reads users from users.json (with reloadOnChange)

    public LoginModel(IOptionsMonitor<AuthOptions> auth) => _auth = auth;

    [BindProperty, Required]
    public string Username { get; set; } = "";

    [BindProperty, Required]
    public string Password { get; set; } = "";

    public string? ErrorMessage { get; set; }

    public void OnGet() { }

    public async Task<IActionResult> OnPostAsync(string? returnUrl = null)
    {
        if (!ModelState.IsValid)
        {
            ErrorMessage = "Please enter username and password.";
            return Page();
        }

        var inputUser = (Username ?? "").Trim();
        var inputPass = Password ?? "";

        if (string.IsNullOrEmpty(inputUser) || string.IsNullOrWhiteSpace(inputPass))
        {
            ErrorMessage = "Please enter username and password";
            return Page();
        }

        // Lookup user from users.json
        var users = _auth.CurrentValue?.Users ?? new List<AuthUser>();
        if (users.Count == 0)
        {
            ErrorMessage = "No users found. Contact your administrator.";
            return Page();
        }

        var user = users.FirstOrDefault(u => u.Username == inputUser && u.Password == inputPass);
        if (user == null)
        {
            ErrorMessage = "Invalid username or password.";
            return Page();
        }

        var avatarUrl = string.IsNullOrWhiteSpace(user.AvatarUrl) ? "/images/avatars/default.svg" : user.AvatarUrl;
        // Create auth cookie
        var claims = new List<Claim>
        {
            new(ClaimTypes.NameIdentifier, user!.Username),
            new(ClaimTypes.Name, string.IsNullOrWhiteSpace(user.DisplayName) ? user.Username : user.DisplayName),
            new("avatar", avatarUrl)
        };

        var identity = new ClaimsIdentity(claims, CookieAuthenticationDefaults.AuthenticationScheme);
        var principal = new ClaimsPrincipal(identity);

        await HttpContext.SignInAsync(CookieAuthenticationDefaults.AuthenticationScheme, principal);

        // Redirect back or to Index
        if (!string.IsNullOrEmpty(returnUrl) && Url.IsLocalUrl(returnUrl))
            return LocalRedirect(returnUrl);

        return RedirectToPage("/Index");
    }
}