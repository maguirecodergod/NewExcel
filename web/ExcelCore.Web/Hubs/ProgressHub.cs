using Microsoft.AspNetCore.SignalR;
using ExcelCore.Web.Shared;

namespace ExcelCore.Web.Hubs;

public sealed class ProgressHub : Hub
{
    public async Task JoinJob(string jobId)
    {
        await Groups.AddToGroupAsync(Context.ConnectionId, jobId);
    }

    public async Task LeaveJob(string jobId)
    {
        await Groups.RemoveFromGroupAsync(Context.ConnectionId, jobId);
    }
}

public static class ProgressHubExtensions
{
    public static async Task SendProgress(this IHubContext<ProgressHub> hub, ProgressDto progress)
    {
        await hub.Clients.Group(progress.JobId).SendAsync("ProgressUpdated", progress);
    }

    public static async Task SendJobCompleted(this IHubContext<ProgressHub> hub, JobDto job)
    {
        await hub.Clients.Group(job.JobId).SendAsync("JobCompleted", job);
    }

    public static async Task SendJobFailed(this IHubContext<ProgressHub> hub, string jobId, string error)
    {
        await hub.Clients.Group(jobId).SendAsync("JobFailed", jobId, error);
    }
}
