using Microsoft.AspNetCore.Authorization;

namespace PDFMergerSplitter.Authorization
{
    public class AppIdAuthorizationHandler : AuthorizationHandler<AppIdRequirement>
    {
        private readonly ILogger<AppIdAuthorizationHandler> _logger;

        public AppIdAuthorizationHandler(ILogger<AppIdAuthorizationHandler> logger)
        {
            _logger = logger;
        }

        protected override Task HandleRequirementAsync(AuthorizationHandlerContext context, AppIdRequirement requirement)
        {
            // Now that claims mapping is disabled and the pipeline is fixed, this will work.
            var appIdClaim = context.User.FindFirst(claim => claim.Type == "appid");

            if (appIdClaim != null && appIdClaim.Value == requirement.AppId)
            {
                _logger.LogInformation("Authorization succeeded. Client app ID '{AppId}' is authorized.", appIdClaim.Value);
                context.Succeed(requirement);
            }
            else
            {
                _logger.LogWarning("Authorization failed. Required app ID claim was not found or did not match.");
                context.Fail();
            }

            return Task.CompletedTask;
        }
    }
}
