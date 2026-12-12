using Microsoft.AspNetCore.Authentication.JwtBearer;
using Microsoft.Identity.Web;
using System.Security.Claims;

var builder = WebApplication.CreateBuilder(args);

// --------------------------------------------------
// 1. Configure Microsoft Entra ID authentication
// --------------------------------------------------
builder.Services
    .AddAuthentication(JwtBearerDefaults.AuthenticationScheme)
    .AddMicrosoftIdentityWebApi(
        builder.Configuration.GetSection("AzureAd"));

// Configure the role claim used by ASP.NET Core.
builder.Services.Configure<JwtBearerOptions>(
    JwtBearerDefaults.AuthenticationScheme,
    options =>
    {
        options.TokenValidationParameters.RoleClaimType =
            "http://schemas.microsoft.com/ws/2008/06/identity/claims/role";
    });

// --------------------------------------------------
// 2. Configure authorization
// --------------------------------------------------
builder.Services.AddAuthorization(options =>
{
    // Only two specific Entra ID users can access the API.
    options.AddPolicy("OnlyTwoUsers", policy =>
    {
        policy.RequireAuthenticatedUser();

        policy.RequireAssertion(context =>
        {
            // Read the Object ID from the authenticated user's token.
            var objectId = context.User.FindFirst(
                "http://schemas.microsoft.com/identity/claims/objectidentifier"
            )?.Value;

            // Print the received Object ID.
            Console.WriteLine($"Received Object ID: {objectId}");

            // Object IDs of the two allowed Entra ID users.
            var allowedUsers = new[]
            {
                "94fe4c3e-918d-4e07-83a0-52da164e1936",
                "a2ba9e8e-304b-4163-8f1d-df7e20a5df0b"
            };

            // Allow access only to these two users.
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
                // Local React frontend.
                "http://localhost:5173",

                // Deployed React frontend on Azure.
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

// CORS must execute before authentication and authorization.
app.UseCors("AllowReact");

// Redirect HTTP requests to HTTPS.
app.UseHttpsRedirection();

// Validate incoming Microsoft Entra ID access tokens.
app.UseAuthentication();

// Apply authorization rules.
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
// Only the two allowed authenticated users can access it.
app.MapGet("/api/profile", (ClaimsPrincipal user) =>
{
    // Read all claims from the validated access token.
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
// Requires both an allowed user ID and Admin role.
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
// Requires both an allowed user ID and Employee role.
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
