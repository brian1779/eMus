using System;
namespace ESHApp.Models
{
	public sealed class AuthOptions
	{
		public List<AuthUser> Users { get; set; } = new();
	}
}

