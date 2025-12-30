using System;
namespace ESHApp.Models
{
	public sealed class AuthUser
	{
		public string Username { get; set; } = "";
		public string DisplayName { get; set; } = "";
		public string? Password { get; set; }
		public string? PasswordHash { get; set; }
		public string? AvatarUrl { get; set; }
	}
}

