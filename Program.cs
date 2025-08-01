using Microsoft.AspNetCore.Authentication.JwtBearer;
using Microsoft.AspNetCore.Authorization;
using Microsoft.IdentityModel.Tokens;
using PDFMergerSplitter.Authorization;
using   PDFMergerSplitter.Helpers;
using PDFMergerSplitter.Interfaces;
using PDFMergerSplitter.Models;
using PDFMergerSplitter.Services;
using System.IdentityModel.Tokens.Jwt;

JwtSecurityTokenHandler.DefaultInboundClaimTypeMap.Clear();

var builder = WebApplication.CreateBuilder(args);

// Log configuration for debugging
var allowedTenants = builder.Configuration.GetSection("AllowedTenants").Get<string[]>() ?? Array.Empty<string>();

// Add services to the container.
builder.Services.AddControllers();
builder.Services.AddEndpointsApiExplorer();
builder.Services.AddSwaggerGen();
builder.Services.AddHttpClient();

builder.Services.AddScoped<MicrosoftGraphHelper>();

// For background queue and processor
builder.Services.AddSingleton<IBackgroundTaskQueue, BackgroundTaskQueue>();
builder.Services.AddHostedService<QueuedHostedService>();

// For PDF Processing logic
builder.Services.AddScoped<IPdfProcessingService, PdfProcessingService>();
builder.Services.AddScoped<IPdfMergeService, PdfMergeService>();

// Register the custom authorization handler - This is correct.
builder.Services.AddSingleton<IAuthorizationHandler, AppIdAuthorizationHandler>();

// For Graph Subscription Management
builder.Services.AddHostedService<GraphSubscriptionManager>();

builder.Services.Configure<GraphWebhookOptions>(
    builder.Configuration.GetSection("GraphWebhook")
);

builder.Services.Configure<AzureAdOptions>(
    builder.Configuration.GetSection("AzureAd")
);

// Add Azure AD authentication with multi-tenant support
builder.Services.AddAuthentication(JwtBearerDefaults.AuthenticationScheme)
    // *** KEY CHANGE: Use AddJwtBearer for direct control ***
    .AddJwtBearer(options =>
    {
        // Tell the handler where to find the token issuer and signing keys
        options.Authority = $"{builder.Configuration["AzureAd:Instance"]}{builder.Configuration["AzureAd:TenantId"]}";

        // Configure the token validation parameters
        options.TokenValidationParameters = new TokenValidationParameters
        {
            ValidateAudience = true,
            ValidAudience = builder.Configuration["AzureAd:Audience"],

            ValidateIssuer = true,
            ValidIssuers = allowedTenants.Select(tid => $"https://sts.windows.net/{tid}/").ToList(),

            ValidateIssuerSigningKey = true,
            ValidateLifetime = true
        };

        // Your logging events are still valuable
        options.Events = new JwtBearerEvents
        {
            OnAuthenticationFailed = context =>
            {
                var logger = context.HttpContext.RequestServices.GetService<ILogger<Program>>();
                logger.LogError(context.Exception, "Authentication failed: {ErrorMessage}", context.Exception.Message);
                return Task.CompletedTask;
            },
            OnTokenValidated = context =>
            {
                var logger = context.HttpContext.RequestServices.GetService<ILogger<Program>>();
                var claims = context.Principal.Claims.Select(c => $"{c.Type}: {c.Value}");
                logger.LogInformation("Token validated. Claims are now present: {Claims}", string.Join(", ", claims));
                return Task.CompletedTask;
            }
        };
    });

// Add the custom authorization policy - This is correct.
builder.Services.AddAuthorization(options =>
{
    var clientId = builder.Configuration["AzureAd:ClientId"];
    options.AddPolicy("ClientAppIdPolicy", policy =>
        policy.Requirements.Add(new AppIdRequirement(clientId)));
});

var app = builder.Build();

// Configure the HTTP request pipeline.
if (app.Environment.IsDevelopment())
{
    app.UseSwagger();
    app.UseSwaggerUI();
}

app.UseHttpsRedirection();

// This order is correct: Authentication then Authorization.
app.UseAuthentication();
app.UseAuthorization();

app.MapControllers();

app.Run();