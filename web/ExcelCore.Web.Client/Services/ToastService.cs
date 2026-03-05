namespace ExcelCore.Web.Client.Services;

public sealed class ToastService
{
    public event Action<ToastMessage>? OnShow;
    public event Action<Guid>? OnHide;

    public void Success(string message, string? title = null) =>
        Show(new ToastMessage(Guid.NewGuid(), ToastLevel.Success, title ?? "Success", message));

    public void Error(string message, string? title = null) =>
        Show(new ToastMessage(Guid.NewGuid(), ToastLevel.Error, title ?? "Error", message));

    public void Info(string message, string? title = null) =>
        Show(new ToastMessage(Guid.NewGuid(), ToastLevel.Info, title ?? "Info", message));

    public void Warning(string message, string? title = null) =>
        Show(new ToastMessage(Guid.NewGuid(), ToastLevel.Warning, title ?? "Warning", message));

    private void Show(ToastMessage toast) => OnShow?.Invoke(toast);
    public void Hide(Guid id) => OnHide?.Invoke(id);
}

public record ToastMessage(Guid Id, ToastLevel Level, string Title, string Message);

public enum ToastLevel { Success, Error, Info, Warning }
