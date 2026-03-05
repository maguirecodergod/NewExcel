using ExcelCore.Web.Shared;
using Microsoft.AspNetCore.Components;
using Microsoft.AspNetCore.SignalR.Client;

namespace ExcelCore.Web.Client.Services;

public sealed class ProgressHubClient : IAsyncDisposable
{
    private HubConnection? _connection;
    private readonly NavigationManager _navigation;

    public event Action<ProgressDto>? OnProgressUpdated;
    public event Action<JobDto>? OnJobCompleted;
    public event Action<string, string>? OnJobFailed;
    public bool IsConnected => _connection?.State == HubConnectionState.Connected;

    public ProgressHubClient(NavigationManager navigation)
    {
        _navigation = navigation;
    }

    public async Task ConnectAsync()
    {
        if (_connection is not null) return;

        _connection = new HubConnectionBuilder()
            .WithUrl(_navigation.ToAbsoluteUri("/hubs/progress"))
            .WithAutomaticReconnect()
            .Build();

        _connection.On<ProgressDto>("ProgressUpdated", p => OnProgressUpdated?.Invoke(p));
        _connection.On<JobDto>("JobCompleted", j => OnJobCompleted?.Invoke(j));
        _connection.On<string, string>("JobFailed", (id, err) => OnJobFailed?.Invoke(id, err));

        await _connection.StartAsync();
    }

    public async Task JoinJobAsync(string jobId)
    {
        await ConnectAsync();
        await _connection!.InvokeAsync("JoinJob", jobId);
    }

    public async Task LeaveJobAsync(string jobId)
    {
        if (_connection is not null)
            await _connection.InvokeAsync("LeaveJob", jobId);
    }

    public async ValueTask DisposeAsync()
    {
        if (_connection is not null)
            await _connection.DisposeAsync();
    }
}
