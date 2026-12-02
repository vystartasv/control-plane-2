using System.Net;
using System.Net.Http.Headers;
using System.Net.Http.Json;
using M365Orchestrator.Domain;
using M365Orchestrator.Workloads.SharePoint.TenantOperations;
using Xunit;

namespace M365Orchestrator.Tests;

public sealed class TenantOnboardingTests
{
    private static readonly Guid TenantId = Guid.NewGuid();
    private static readonly Guid ClientId = Guid.NewGuid();
    private static readonly Guid GraphResource = Guid.NewGuid();
    private static readonly Guid SharePointResource = Guid.NewGuid();
    private static readonly Guid DirectoryRead = Guid.NewGuid();
    private static readonly Guid GraphSites = Guid.NewGuid();
    private static readonly Guid SharePointSites = Guid.NewGuid();
    private static readonly Guid SharePointSettings = Guid.NewGuid();

    [Fact]
    public async Task SettingsPermissionAssignedToGraphDoesNotSatisfyTheSharePointRequirement()
    {
        using var http = new HttpClient(new ResponseHandler(request => request.RequestUri!.AbsolutePath switch
        {
            "/v1.0/organization" => Organization(),
            var path when path.EndsWith("/appRoleAssignments", StringComparison.Ordinal) => Json(new
            {
                value = new[]
                {
                    new { resourceId = GraphResource, appRoleId = DirectoryRead },
                    new { resourceId = GraphResource, appRoleId = GraphSites },
                    new { resourceId = SharePointResource, appRoleId = SharePointSites },
                    new { resourceId = GraphResource, appRoleId = SharePointSettings }
                }
            }),
            var path when path == $"/v1.0/servicePrincipals/{GraphResource:D}" => Json(new
            {
                appId = "00000003-0000-0000-c000-000000000000",
                appRoles = new[] { Role(DirectoryRead, "Directory.Read.All"), Role(GraphSites, "Sites.FullControl.All"),
                    Role(SharePointSettings, "SharePointTenantSettings.ReadWrite.All") }
            }),
            var path when path == $"/v1.0/servicePrincipals/{SharePointResource:D}" => Json(new
            {
                appId = "00000003-0000-0ff1-ce00-000000000000",
                appRoles = new[] { Role(SharePointSites, "Sites.FullControl.All") }
            }),
            _ => throw new InvalidOperationException("Unexpected Microsoft Graph request.")
        }));

        var failure = await Assert.ThrowsAsync<WorkloadHttpException>(() => Operations(http).OnboardAsync(TenantId, null, default));
        Assert.Equal(HttpStatusCode.Forbidden, failure.StatusCode);
        Assert.Contains("Office 365 SharePoint Online application permission SharePointTenantSettings.ReadWrite.All", failure.Message);
    }

    [Fact]
    public async Task RejectsAnAppRoleAssignmentContinuationOnAnotherHost()
    {
        var requests = 0;
        using var http = new HttpClient(new ResponseHandler(request =>
        {
            requests++;
            if (request.RequestUri!.AbsolutePath == "/v1.0/organization")
                return Organization();
            return Json(new Dictionary<string, object>
            {
                ["value"] = Array.Empty<object>(),
                ["@odata.nextLink"] = "https://example.invalid/v1.0/servicePrincipals"
            });
        }));

        await Assert.ThrowsAsync<InvalidDataException>(() => Operations(http).OnboardAsync(TenantId, null, default));
        Assert.Equal(2, requests);
    }

    [Fact]
    public async Task PreservesGraphRetryDelayAndRequestId()
    {
        var requestId = Guid.NewGuid().ToString();
        using var http = new HttpClient(new ResponseHandler(_ =>
        {
            var response = new HttpResponseMessage(HttpStatusCode.TooManyRequests);
            response.Headers.RetryAfter = new RetryConditionHeaderValue(TimeSpan.FromSeconds(42));
            response.Headers.Add("request-id", requestId);
            return response;
        }));

        var error = await Assert.ThrowsAsync<WorkloadHttpException>(() => Operations(http).OnboardAsync(TenantId, null, default));
        Assert.Equal(HttpStatusCode.TooManyRequests, error.StatusCode);
        Assert.Equal(TimeSpan.FromSeconds(42), error.RetryAfter);
        Assert.Equal(requestId, error.RequestId);
    }

    private static SharePointTenantOperations Operations(HttpClient http) => new(http, new FakeTokens(), null!, ClientId, null!);

    private static HttpResponseMessage Organization() => Json(new
    {
        value = new[]
        {
            new
            {
                id = TenantId, displayName = "Fabrikam",
                verifiedDomains = new[] { new { isDefault = true, name = "fabrikam.example" } }
            }
        }
    });

    private static object Role(Guid id, string value) => new { id, value, isEnabled = true, allowedMemberTypes = new[] { "Application" } };

    private static HttpResponseMessage Json(object value) => new(HttpStatusCode.OK) { Content = JsonContent.Create(value) };

    private sealed class FakeTokens : IEntraTokens
    {
        public Task<string> GetAsync(Guid tenantId, string resource, CancellationToken ct)
        {
            Assert.Equal(TenantId, tenantId);
            Assert.Equal("https://graph.microsoft.com", resource);
            return Task.FromResult("test-token");
        }
    }

    private sealed class ResponseHandler(Func<HttpRequestMessage, HttpResponseMessage> respond) : HttpMessageHandler
    {
        protected override Task<HttpResponseMessage> SendAsync(HttpRequestMessage request, CancellationToken cancellationToken)
        {
            Assert.Equal("graph.microsoft.com", request.RequestUri!.Host);
            Assert.Equal(new AuthenticationHeaderValue("Bearer", "test-token"), request.Headers.Authorization);
            return Task.FromResult(respond(request));
        }
    }
}
