using Microsoft.AspNetCore.Builder;
using Microsoft.AspNetCore.Hosting;
using Microsoft.Extensions.DependencyInjection;

namespace ExcelMcpServer.Mcp.Server
{
    /// <summary>
    /// ASP.NET Core pipeline. Services are registered by McpHttpHost.
    /// </summary>
    public sealed class Startup
    {
        public void ConfigureServices(IServiceCollection services)
        {
        }

        public void Configure(IApplicationBuilder app, IHostingEnvironment env)
        {
            app.UseMiddleware<McpHttpMiddleware>();
        }
    }
}
