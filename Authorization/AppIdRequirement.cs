using Microsoft.AspNetCore.Authorization;

namespace PDFMergerSplitter.Authorization
{
    public class AppIdRequirement : IAuthorizationRequirement
    {
        public string AppId { get; }

        public AppIdRequirement(string appId)
        {
            AppId = appId;
        }
    }
}
