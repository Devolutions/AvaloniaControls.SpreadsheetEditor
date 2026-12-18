namespace SpreadsheetEditor.Controls;

using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Threading;
using System.Threading.Tasks;

using Avalonia.Threading;
using global::SpreadsheetEditor.Controls.Models;
using global::SpreadsheetEditor.Controls.ViewModels;
using global::SpreadsheetEditor.Controls.Xls;

public partial class SpreadsheetEditor
{
    private XlsFile.Document? legacyXls;
    private CancellationTokenSource? pendingXlsLoad;

    /// <summary>Whether the editor has an original Excel 97–2003 workbook to save back to.</summary>
    public bool HasXlsSource => this.legacyXls is not null;

    private bool CanChangeWorkbookStructure => !this.IsReadOnly && !this.HasXlsSource;

    /// <summary>Opens an Excel 97–2003 (.xls) workbook and retains its original format for saving.</summary>
    public void OpenXls(Stream stream)
    {
        using MemoryStream buffer = new();
        stream.CopyTo(buffer);
        var prepared = PrepareXls(buffer.ToArray(), CancellationToken.None);
        this.CancelWorkbookLoad();
        this.LoadXls(prepared);
    }

    /// <summary>Opens an Excel 97–2003 (.xls) workbook without parsing it on the UI thread.</summary>
    public async Task OpenXlsAsync(Stream stream, CancellationToken cancellationToken = default)
    {
        this.CancelPendingXlsLoad();
        using CancellationTokenSource load = CancellationTokenSource.CreateLinkedTokenSource(cancellationToken);
        this.pendingXlsLoad = load;
        this.LoadingOverlay.IsVisible = true;
        CancellationToken token = load.Token;
        try
        {
            using MemoryStream buffer = new();
            await stream.CopyToAsync(buffer, token);
            byte[] bytes = buffer.ToArray();
            var prepared = await Task.Run(() => PrepareXls(bytes, token), token);
            if (ReferenceEquals(this.pendingXlsLoad, load))
            {
                token.ThrowIfCancellationRequested();
                this.pendingXlsLoad = null;
                this.LoadingOverlay.IsVisible = false;
                this.CancelWorkbookLoad();
                this.LoadXls(prepared);
            }
        }
        catch (OperationCanceledException) when (!cancellationToken.IsCancellationRequested)
        {
            // A newer workbook replaced this load.
        }
        finally
        {
            if (ReferenceEquals(this.pendingXlsLoad, load))
            {
                this.LoadingOverlay.IsVisible = false;
                this.pendingXlsLoad = null;
            }
        }
    }

    /// <summary>Applies workbook edits to the original Excel 97–2003 file structure.</summary>
    public void SaveXls(Stream stream)
    {
        var snapshot = this.CaptureXlsSave();
        XlsFile.Write(stream, snapshot.Source, snapshot.Sheets, CancellationToken.None);
    }

    /// <summary>Captures editor data on the UI thread and writes it as Excel 97–2003 in the background.</summary>
    public async Task SaveXlsAsync(Stream stream, CancellationToken cancellationToken = default)
    {
        var snapshot = Dispatcher.UIThread.CheckAccess()
            ? this.CaptureXlsSave()
            : await Dispatcher.UIThread.InvokeAsync(this.CaptureXlsSave, DispatcherPriority.Normal);
        await Task.Run(() => XlsFile.Write(stream, snapshot.Source, snapshot.Sheets, cancellationToken), cancellationToken)
            .ConfigureAwait(false);
    }

    private static (XlsFile.Document Document, List<SpreadsheetViewModel> Sheets) PrepareXls(byte[] bytes, CancellationToken token)
    {
        IReadOnlyList<(string Name, SheetData Data)> workbook = XlsFile.Read(bytes, token);
        List<SpreadsheetViewModel> prepared = new(workbook.Count);
        foreach ((string name, SheetData data) in workbook)
        {
            token.ThrowIfCancellationRequested();
            prepared.Add(PrepareSheet(name, data));
        }
        return (new XlsFile.Document(bytes, SnapshotXls(prepared)), prepared);
    }

    private void LoadXls((XlsFile.Document Document, List<SpreadsheetViewModel> Sheets) prepared)
    {
        this.SetXlsSource(prepared.Document);
        this.LoadPreparedWorkbook(prepared.Sheets);
    }

    private void SetXlsSource(XlsFile.Document? document)
    {
        this.legacyXls = document;
        this.Grid.AllowStructuralEdits = document is null;
    }

    private void CancelPendingXlsLoad()
    {
        if (this.pendingXlsLoad is { } load)
        {
            this.pendingXlsLoad = null;
            load.Cancel();
            this.LoadingOverlay.IsVisible = false;
        }
    }

    private (XlsFile.Document Source, IReadOnlyList<(string Name, SheetData Data)> Sheets) CaptureXlsSave()
    {
        XlsFile.Document source = this.legacyXls ??
            throw new InvalidOperationException("Open an Excel 97–2003 workbook before saving in that format.");
        this.editDirtyNotifications.Clear();
        return (source, SnapshotXls(this.sheets));
    }

    private static IReadOnlyList<(string Name, SheetData Data)> SnapshotXls(IEnumerable<SpreadsheetViewModel> sheets) =>
        sheets.Select(static sheet => (sheet.Name, CaptureSheetData(sheet))).ToArray();
}
