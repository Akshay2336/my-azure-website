using Microsoft.AspNetCore.Authentication.JwtBearer;
using Microsoft.Identity.Web;
using Microsoft.IdentityModel.Tokens;
using System.Security.Claims;

var builder = WebApplication.CreateBuilder(args);

// --------------------------------------------------
// 1. Configure Microsoft Entra ID authentication
// --------------------------------------------------
builder.Services
    .AddAuthentication(JwtBearerDefaults.AuthenticationScheme)
    .AddMicrosoftIdentityWebApi(
        builder.Configuration.GetSection("AzureAd"),
        options =>
        {
            // Tell ASP.NET Core which claim represents user roles.
            options.TokenValidationParameters.RoleClaimType =
                "http://schemas.microsoft.com/ws/2008/06/identity/claims/role";
        });

// --------------------------------------------------
// 2. Configure authorization
// --------------------------------------------------
builder.Services.AddAuthorization(options =>
{
    // Only the two specified Entra ID users can access
    // endpoints protected by this policy.
    options.AddPolicy("OnlyTwoUsers", policy =>
    {
        policy.RequireAuthenticatedUser();

        policy.RequireAssertion(context =>
        {
            // Read the authenticated user's Object ID.
            var objectId = context.User.FindFirst(
                "http://schemas.microsoft.com/identity/claims/objectidentifier"
            )?.Value;

            Console.WriteLine($"Received Object ID: {objectId}");

            // Allowed Entra ID user Object IDs.
            var allowedUsers = new[]
            {
                "94fe4c3e-918d-4e07-83a0-52da164e1936",
                "a2ba9e8e-304b-4163-8f1d-df7e20a5df0b"
            };

            // Allow only these two users.
            return allowedUsers.Contains(
                objectId,
                StringComparer.OrdinalIgnoreCase);
        });
    });
});

// --------------------------------------------------
// 3. Configure CORS for React frontend
// --------------------------------------------------
builder.Services.AddCors(options =>
{
    options.AddPolicy("AllowReact", policy =>
    {
        policy
            .WithOrigins(
                "http://localhost:5173",
                "https://entra-login-web-akshay-ghbagzdpdkekbyfz.indiasouthcentral-01.azurewebsites.net"
            )
            .AllowAnyHeader()
            .AllowAnyMethod();
    });
});

// --------------------------------------------------
// 4. Configure OpenAPI
// --------------------------------------------------
builder.Services.AddOpenApi();

var app = builder.Build();

// --------------------------------------------------
// 5. Configure HTTP request pipeline
// --------------------------------------------------
if (app.Environment.IsDevelopment())
{
    app.MapOpenApi();
}

app.UseCors("AllowReact");

app.UseHttpsRedirection();

app.UseAuthentication();

app.UseAuthorization();

// --------------------------------------------------
// 6. Public endpoint
// --------------------------------------------------
app.MapGet("/", () =>
{
    return Results.Ok(new
    {
        Message = "Entra Login API is running."
    });
});

// --------------------------------------------------
// 7. Protected profile endpoint
// --------------------------------------------------
// Both allowed users can access their profile.
app.MapGet("/api/profile", (ClaimsPrincipal user) =>
{
    var claims = user.Claims.Select(claim => new
    {
        Type = claim.Type,
        Value = claim.Value
    });

    return Results.Ok(new
    {
        Message = "Authentication successful!",
        Claims = claims
    });
})
.RequireAuthorization("OnlyTwoUsers");

// --------------------------------------------------
// 8. Admin-only endpoint
// --------------------------------------------------
// Only users with the Admin role can access this.
app.MapGet("/api/admin", () =>
{
    return Results.Ok(new
    {
        Message = "Welcome Admin!",
        Access = "Full administrator access."
    });
})
.RequireAuthorization("OnlyTwoUsers")
.RequireAuthorization(policy =>
    policy.RequireRole("Admin"));

// --------------------------------------------------
// 9. Employee-only endpoint
// --------------------------------------------------
// Only users with the Employee role can access this.
app.MapGet("/api/employee", () =>
{
    return Results.Ok(new
    {
        Message = "Welcome Employee!",
        Access = "Employee access granted."
    });
})
.RequireAuthorization("OnlyTwoUsers")
.RequireAuthorization(policy =>
    policy.RequireRole("Employee"));

// --------------------------------------------------
// 10. Start the application
// --------------------------------------------------
app.Run();
