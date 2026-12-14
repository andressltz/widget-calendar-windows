using System;
using System.Collections.Concurrent;
using System.Collections.Generic;
using System.IO;
using System.Runtime.InteropServices;
using System.Threading;
using System.Threading.Tasks;
using Microsoft.Web.WebView2.Core;
using Windows.Foundation;

namespace UnifiedCalendarWidget.Services
{
    internal sealed class OutlookWebFetchResult
    {
        public string? GraphAccessToken { get; init; }
        public IReadOnlyList<string> CapturedJsonPayloads { get; init; } = Array.Empty<string>();
        public string StatusNote { get; init; } = string.Empty;
    }

    /// <summary>
    /// Gerencia uma sessão WebView2 isolada em thread STA dedicada utilizando
    /// SSO da conta Microsoft do Windows/Edge (sem necessidade de ClientId no Entra ID).
    /// </summary>
    internal sealed class OutlookWebViewSession : IDisposable
    {
        private const string CorporateCalendarUrl = "https://outlook.office.com/calendar/view/week";
        private const string PersonalCalendarUrl = "https://outlook.live.com/calendar/view/week";
        private static readonly string[] WatchedUrlFilters =
        {
            "https://graph.microsoft.com/*",
            "https://outlook.office.com/*",
            "https://outlook.office365.com/*",
            "https://outlook.cloud.microsoft/*",
            "https://outlook.live.com/*",
            "https://substrate.office.com/*"
        };

        private readonly SemaphoreSlim _fetchLock = new(1, 1);
        private readonly ConcurrentQueue<Action> _staQueue = new();
        private readonly ManualResetEventSlim _staReady = new(false);

        private Thread? _staThread;
        private IntPtr _hwnd;
        private WndProcDelegate? _wndProcDelegate;
        private CoreWebView2Environment? _environment;
        private CoreWebView2Controller? _controller;
        private CoreWebView2? _coreWebView2;

        // Estado da coleta atual (mantido exclusivamente em memória)
        private readonly object _captureLock = new();
        private readonly List<string> _capturedPayloads = new();
        private string? _graphAccessToken;
        private TaskCompletionSource<bool>? _payloadArrivedTcs;
        private TaskCompletionSource<bool>? _interactiveCancelledTcs;
        private bool _isInteractivePromptVisible;
        private bool _triedPersonalFallback;
        private bool _disposed;

        /// <summary>
        /// Navega silenciosamente para o Outlook Web usando o SSO do Windows e captura
        /// os payloads de calendário (e eventual token Graph em memória).
        /// Exibe a janela apenas se o login interativo/MFA for necessário.
        /// </summary>
        public async Task<OutlookWebFetchResult> FetchCalendarPayloadAsync(CancellationToken cancellationToken)
        {
            if (_disposed)
            {
                return new OutlookWebFetchResult { StatusNote = "Sessão encerrada" };
            }

            await _fetchLock.WaitAsync(cancellationToken).ConfigureAwait(false);
            try
            {
                WidgetDiagnostics.Log("WebView2", "Iniciando coleta de eventos do Outlook.");
                EnsureStaThreadStarted();
                await RunOnStaThreadAsync(EnsureWebViewInitializedAsync).ConfigureAwait(false);

                lock (_captureLock)
                {
                    _capturedPayloads.Clear();
                    _triedPersonalFallback = false;
                    _payloadArrivedTcs = new TaskCompletionSource<bool>(TaskCreationOptions.RunContinuationsAsynchronously);
                    _interactiveCancelledTcs = new TaskCompletionSource<bool>(TaskCreationOptions.RunContinuationsAsynchronously);
                }

                await RunOnStaThreadAsync(() =>
                {
                    _coreWebView2?.Navigate(CorporateCalendarUrl);
                    return Task.CompletedTask;
                }).ConfigureAwait(false);

                // Aguarda SSO silencioso capturar os dados de calendário; se ficar preso
                // na tela de login por > 8s, mostra a janela para o usuário concluir uma vez.
                using var silentTimeoutCts = CancellationTokenSource.CreateLinkedTokenSource(cancellationToken);
                silentTimeoutCts.CancelAfter(TimeSpan.FromSeconds(8));

                Task payloadTask;
                Task cancelWindowTask;
                lock (_captureLock)
                {
                    payloadTask = _payloadArrivedTcs!.Task;
                    cancelWindowTask = _interactiveCancelledTcs!.Task;
                }

                await Task.WhenAny(
                    payloadTask,
                    cancelWindowTask,
                    Task.Delay(Timeout.Infinite, silentTimeoutCts.Token)
                ).ConfigureAwait(false);

                if (!payloadTask.IsCompleted && !cancelWindowTask.IsCompleted && !cancellationToken.IsCancellationRequested)
                {
                    string currentUri = await RunOnStaThreadAsync(() =>
                        Task.FromResult(_coreWebView2?.Source ?? string.Empty)).ConfigureAwait(false);
                    WidgetDiagnostics.Log("WebView2", $"Após 8s, URL atual: {SanitizeUrl(currentUri)}");

                    if (IsLoginUrl(currentUri))
                    {
                        WidgetDiagnostics.Log("WebView2", "Exibindo janela de login interativo do Outlook.");
                        await RunOnStaThreadAsync(() =>
                        {
                            ShowHostWindow();
                            return Task.CompletedTask;
                        }).ConfigureAwait(false);

                        using var interactiveTimeoutCts = CancellationTokenSource.CreateLinkedTokenSource(cancellationToken);
                        interactiveTimeoutCts.CancelAfter(TimeSpan.FromSeconds(120));

                        await Task.WhenAny(
                            payloadTask,
                            cancelWindowTask,
                            Task.Delay(Timeout.Infinite, interactiveTimeoutCts.Token)
                        ).ConfigureAwait(false);
                    }
                    else
                    {
                        using var extraCts = CancellationTokenSource.CreateLinkedTokenSource(cancellationToken);
                        extraCts.CancelAfter(TimeSpan.FromSeconds(14));
                        await Task.WhenAny(payloadTask, Task.Delay(Timeout.Infinite, extraCts.Token)).ConfigureAwait(false);
                    }
                }

                // Breve janela de acomodação caso múltiplas chamadas de calendário cheguem juntas
                if (payloadTask.IsCompleted)
                {
                    await Task.Delay(TimeSpan.FromMilliseconds(1500), cancellationToken).ConfigureAwait(false);
                }

                await RunOnStaThreadAsync(() =>
                {
                    HideHostWindow();
                    return Task.CompletedTask;
                }).ConfigureAwait(false);

                lock (_captureLock)
                {
                    string note = _capturedPayloads.Count > 0 || !string.IsNullOrEmpty(_graphAccessToken)
                        ? "OK"
                        : cancelWindowTask.IsCompleted
                            ? "Login cancelado"
                            : "Sem resposta de calendário";

                    WidgetDiagnostics.Log("WebView2", $"Coleta finalizada: {_capturedPayloads.Count} payloads, GraphToken={!string.IsNullOrEmpty(_graphAccessToken)}, Status={note}");
                    return new OutlookWebFetchResult
                    {
                        GraphAccessToken = _graphAccessToken,
                        CapturedJsonPayloads = _capturedPayloads.ToArray(),
                        StatusNote = note
                    };
                }
            }
            catch (OperationCanceledException)
            {
                return new OutlookWebFetchResult { StatusNote = "Tempo esgotado" };
            }
            catch (Exception ex)
            {
                WidgetDiagnostics.Log("WebView2", $"Erro na sessão WebView2: {ex}");
                return new OutlookWebFetchResult { StatusNote = "Erro WebView2" };
            }
            finally
            {
                _fetchLock.Release();
            }
        }

        private void EnsureStaThreadStarted()
        {
            if (_staThread != null)
            {
                _staReady.Wait();
                return;
            }

            _staThread = new Thread(StaMessageLoop)
            {
                IsBackground = true,
                Name = "OutlookWebView2STA"
            };
            _staThread.SetApartmentState(ApartmentState.STA);
            _staThread.Start();
            _staReady.Wait();
        }

        private void StaMessageLoop()
        {
            try
            {
                CreateHostWindow();
            }
            catch (Exception ex)
            {
                WidgetDiagnostics.Log("WebView2", $"Falha ao criar janela host: {ex.Message}");
            }
            finally
            {
                _staReady.Set();
            }

            while (GetMessageW(out var msg, IntPtr.Zero, 0, 0) > 0)
            {
                TranslateMessage(ref msg);
                DispatchMessageW(ref msg);
            }
        }

        private void CreateHostWindow()
        {
            IntPtr hInstance = GetModuleHandleW(null);
            string className = $"UnifiedCalendarWebViewHost_{Guid.NewGuid():N}";
            _wndProcDelegate = HostWndProc;

            var wc = new WNDCLASSEXW
            {
                cbSize = (uint)Marshal.SizeOf<WNDCLASSEXW>(),
                lpfnWndProc = Marshal.GetFunctionPointerForDelegate(_wndProcDelegate),
                hInstance = hInstance,
                lpszClassName = className
            };

            RegisterClassExW(ref wc);

            _hwnd = CreateWindowExW(
                0,
                className,
                "Entrar no Outlook — Unified Calendar Widget",
                WS_OVERLAPPEDWINDOW,
                CW_USEDEFAULT,
                CW_USEDEFAULT,
                520,
                700,
                IntPtr.Zero,
                IntPtr.Zero,
                hInstance,
                IntPtr.Zero);
        }

        private IntPtr HostWndProc(IntPtr hwnd, uint msg, IntPtr wParam, IntPtr lParam)
        {
            switch (msg)
            {
                case WM_APP_RUN:
                    while (_staQueue.TryDequeue(out var action))
                    {
                        try
                        {
                            action();
                        }
                        catch (Exception ex)
                        {
                            WidgetDiagnostics.Log("WebView2", $"Erro STA: {ex.Message}");
                        }
                    }
                    return IntPtr.Zero;

                case WM_SIZE:
                    if (_controller != null && GetClientRect(hwnd, out var rect))
                    {
                        _controller.Bounds = new Rect(0, 0, rect.Right - rect.Left, rect.Bottom - rect.Top);
                    }
                    return IntPtr.Zero;

                case WM_CLOSE:
                    HideHostWindow();
                    lock (_captureLock)
                    {
                        _interactiveCancelledTcs?.TrySetResult(true);
                    }
                    return IntPtr.Zero;

                case WM_DESTROY:
                    PostQuitMessage(0);
                    return IntPtr.Zero;
            }

            return DefWindowProcW(hwnd, msg, wParam, lParam);
        }

        private Task RunOnStaThreadAsync(Func<Task> action)
        {
            var tcs = new TaskCompletionSource<bool>(TaskCreationOptions.RunContinuationsAsynchronously);
            _staQueue.Enqueue(async () =>
            {
                try
                {
                    await action();
                    tcs.TrySetResult(true);
                }
                catch (Exception ex)
                {
                    tcs.TrySetException(ex);
                }
            });
            PostMessageW(_hwnd, WM_APP_RUN, IntPtr.Zero, IntPtr.Zero);
            return tcs.Task;
        }

        private Task<T> RunOnStaThreadAsync<T>(Func<Task<T>> action)
        {
            var tcs = new TaskCompletionSource<T>(TaskCreationOptions.RunContinuationsAsynchronously);
            _staQueue.Enqueue(async () =>
            {
                try
                {
                    var result = await action();
                    tcs.TrySetResult(result);
                }
                catch (Exception ex)
                {
                    tcs.TrySetException(ex);
                }
            });
            PostMessageW(_hwnd, WM_APP_RUN, IntPtr.Zero, IntPtr.Zero);
            return tcs.Task;
        }

        private async Task EnsureWebViewInitializedAsync()
        {
            if (_coreWebView2 != null)
            {
                return;
            }

            string userDataFolder = Path.Combine(
                Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
                "UnifiedCalendarWidget",
                "WebView2");
            Directory.CreateDirectory(userDataFolder);

            var options = new CoreWebView2EnvironmentOptions
            {
                AllowSingleSignOnUsingOSPrimaryAccount = true
            };

            _environment = await CoreWebView2Environment.CreateWithOptionsAsync(
                string.Empty,
                userDataFolder,
                options);

            var windowRef = CoreWebView2ControllerWindowReference.CreateFromWindowHandle((ulong)_hwnd.ToInt64());
            _controller = await _environment.CreateCoreWebView2ControllerAsync(windowRef);

            if (GetClientRect(_hwnd, out var rect))
            {
                _controller.Bounds = new Rect(0, 0, rect.Right - rect.Left, rect.Bottom - rect.Top);
            }

            _controller.IsVisible = true;
            _coreWebView2 = _controller.CoreWebView2;

            foreach (var filter in WatchedUrlFilters)
            {
                _coreWebView2.AddWebResourceRequestedFilter(filter, CoreWebView2WebResourceContext.All);
            }

            _coreWebView2.WebResourceRequested += OnWebResourceRequested;
            _coreWebView2.WebResourceResponseReceived += OnWebResourceResponseReceived;
            _coreWebView2.NavigationStarting += OnNavigationStarting;
            _coreWebView2.NavigationCompleted += OnNavigationCompleted;

            WidgetDiagnostics.Log("WebView2", "CoreWebView2 inicializado com SSO habilitado.");
        }

        private void OnNavigationStarting(CoreWebView2 sender, CoreWebView2NavigationStartingEventArgs args)
        {
            WidgetDiagnostics.Log("WebView2", $"Navegando para: {SanitizeUrl(args.Uri)}");
            if (_isInteractivePromptVisible && IsOutlookHost(args.Uri))
            {
                HideHostWindow();
            }
        }

        private async void OnNavigationCompleted(CoreWebView2 sender, CoreWebView2NavigationCompletedEventArgs args)
        {
            try
            {
                string currentUri = sender.Source ?? string.Empty;
                WidgetDiagnostics.Log("WebView2", $"Navegação concluída (Success={args.IsSuccess}, Status={args.WebErrorStatus}): {SanitizeUrl(currentUri)}");

                if (!_triedPersonalFallback &&
                    currentUri.Contains("login.microsoftonline.com", StringComparison.OrdinalIgnoreCase))
                {
                    string bodyText = await sender.ExecuteScriptAsync("document.body ? document.body.innerText : ''");
                    if (bodyText.Contains("personal account", StringComparison.OrdinalIgnoreCase) ||
                        bodyText.Contains("conta pessoal", StringComparison.OrdinalIgnoreCase))
                    {
                        _triedPersonalFallback = true;
                        WidgetDiagnostics.Log("WebView2", "Conta pessoal detectada; redirecionando para outlook.live.com.");
                        sender.Navigate(PersonalCalendarUrl);
                    }
                }
            }
            catch
            {
                // Ignora falhas de inspeção pós-navegação
            }
        }

        private void OnWebResourceRequested(CoreWebView2 sender, CoreWebView2WebResourceRequestedEventArgs args)
        {
            try
            {
                if (!args.Request.Headers.Contains("Authorization"))
                {
                    return;
                }

                string authHeader = args.Request.Headers.GetHeader("Authorization");
                if (!authHeader.StartsWith("Bearer ", StringComparison.OrdinalIgnoreCase))
                {
                    return;
                }

                string token = authHeader.Substring("Bearer ".Length).Trim();
                if (string.IsNullOrEmpty(token))
                {
                    return;
                }

                if (args.Request.Uri.StartsWith("https://graph.microsoft.com/", StringComparison.OrdinalIgnoreCase))
                {
                    lock (_captureLock)
                    {
                        _graphAccessToken = token;
                        _payloadArrivedTcs?.TrySetResult(true);
                    }
                    WidgetDiagnostics.Log("WebView2", "Token Graph capturado em memória.");
                }
            }
            catch
            {
                // Ignora falhas pontuais de leitura de header
            }
        }

        private async void OnWebResourceResponseReceived(
            CoreWebView2 sender,
            CoreWebView2WebResourceResponseReceivedEventArgs args)
        {
            try
            {
                if (args.Response == null || args.Response.StatusCode < 200 || args.Response.StatusCode >= 300)
                {
                    return;
                }

                string uri = args.Request.Uri;
                if (!IsCandidateApiEndpoint(uri))
                {
                    return;
                }

                using var randomStream = await args.Response.GetContentAsync();
                if (randomStream == null)
                {
                    return;
                }

                using var netStream = randomStream.AsStreamForRead();
                using var reader = new StreamReader(netStream);
                string content = await reader.ReadToEndAsync();

                if (string.IsNullOrWhiteSpace(content))
                {
                    return;
                }

                if (!LooksLikeCalendarJson(content))
                {
                    return;
                }

                WidgetDiagnostics.Log("WebView2", $"Payload de calendário capturado ({content.Length} bytes) de: {SanitizeUrl(uri)}");

                lock (_captureLock)
                {
                    _capturedPayloads.Add(content);
                    _payloadArrivedTcs?.TrySetResult(true);
                }
            }
            catch
            {
                // Alguns responses não expõem corpo (ex: preflight/stream indisponível); ignora silenciosamente
            }
        }

        private void ShowHostWindow()
        {
            if (_hwnd == IntPtr.Zero)
            {
                return;
            }

            _isInteractivePromptVisible = true;
            ShowWindow(_hwnd, SW_SHOW);
            SetForegroundWindow(_hwnd);
        }

        private void HideHostWindow()
        {
            if (_hwnd == IntPtr.Zero)
            {
                return;
            }

            _isInteractivePromptVisible = false;
            ShowWindow(_hwnd, SW_HIDE);
        }

        private static bool IsLoginUrl(string uri) =>
            uri.Contains("login.microsoftonline.com", StringComparison.OrdinalIgnoreCase) ||
            uri.Contains("login.live.com", StringComparison.OrdinalIgnoreCase) ||
            uri.Contains("account.live.com", StringComparison.OrdinalIgnoreCase);

        private static bool IsOutlookHost(string uri) =>
            uri.StartsWith("https://outlook.office.com/", StringComparison.OrdinalIgnoreCase) ||
            uri.StartsWith("https://outlook.office365.com/", StringComparison.OrdinalIgnoreCase) ||
            uri.StartsWith("https://outlook.cloud.microsoft/", StringComparison.OrdinalIgnoreCase) ||
            uri.StartsWith("https://outlook.live.com/", StringComparison.OrdinalIgnoreCase);

        private static bool IsCandidateApiEndpoint(string uri) =>
            uri.Contains("service.svc", StringComparison.OrdinalIgnoreCase) ||
            uri.Contains("GetCalendarView", StringComparison.OrdinalIgnoreCase) ||
            uri.Contains("calendarview", StringComparison.OrdinalIgnoreCase) ||
            uri.Contains("FindItem", StringComparison.OrdinalIgnoreCase) ||
            uri.Contains("substrate.office.com", StringComparison.OrdinalIgnoreCase) ||
            uri.Contains("graph.microsoft.com", StringComparison.OrdinalIgnoreCase);

        private static bool LooksLikeCalendarJson(string json)
        {
            string trimmed = json.TrimStart();
            if (!trimmed.StartsWith("{", StringComparison.Ordinal) && !trimmed.StartsWith("[", StringComparison.Ordinal))
            {
                return false;
            }

            return json.Contains("CalendarItem", StringComparison.OrdinalIgnoreCase) ||
                   (json.Contains("\"Subject\"", StringComparison.Ordinal) && json.Contains("\"Start\"", StringComparison.Ordinal)) ||
                   (json.Contains("\"subject\"", StringComparison.Ordinal) && json.Contains("\"start\"", StringComparison.Ordinal));
        }

        private static string SanitizeUrl(string url)
        {
            if (string.IsNullOrEmpty(url))
            {
                return string.Empty;
            }

            int q = url.IndexOf('?');
            if (q < 0)
            {
                return url;
            }

            // Mantém apenas parâmetro action= quando for service.svc para facilitar diagnóstico sem vazar query strings
            if (url.Contains("service.svc", StringComparison.OrdinalIgnoreCase))
            {
                int actionIdx = url.IndexOf("action=", q, StringComparison.OrdinalIgnoreCase);
                if (actionIdx >= 0)
                {
                    int amp = url.IndexOf('&', actionIdx);
                    string actionPart = amp > actionIdx ? url.Substring(actionIdx, amp - actionIdx) : url.Substring(actionIdx);
                    return $"{url.Substring(0, q)}?{actionPart}";
                }
            }

            return url.Substring(0, q);
        }

        public void Dispose()
        {
            if (_disposed)
            {
                return;
            }

            _disposed = true;
            if (_hwnd != IntPtr.Zero)
            {
                _staQueue.Enqueue(() =>
                {
                    _controller?.Close();
                    _controller = null;
                    _coreWebView2 = null;
                    DestroyWindow(_hwnd);
                    _hwnd = IntPtr.Zero;
                });
                PostMessageW(_hwnd, WM_APP_RUN, IntPtr.Zero, IntPtr.Zero);
            }

            _fetchLock.Dispose();
            _staReady.Dispose();
        }

        #region Win32 Interop

        private const uint WS_OVERLAPPEDWINDOW = 0x00CF0000;
        private const int CW_USEDEFAULT = unchecked((int)0x80000000);
        private const int SW_HIDE = 0;
        private const int SW_SHOW = 5;
        private const uint WM_DESTROY = 0x0002;
        private const uint WM_SIZE = 0x0005;
        private const uint WM_CLOSE = 0x0010;
        private const uint WM_APP_RUN = 0x8001;

        private delegate IntPtr WndProcDelegate(IntPtr hwnd, uint msg, IntPtr wParam, IntPtr lParam);

        [StructLayout(LayoutKind.Sequential, CharSet = CharSet.Unicode)]
        private struct WNDCLASSEXW
        {
            public uint cbSize;
            public uint style;
            public IntPtr lpfnWndProc;
            public int cbClsExtra;
            public int cbWndExtra;
            public IntPtr hInstance;
            public IntPtr hIcon;
            public IntPtr hCursor;
            public IntPtr hbrBackground;
            public string? lpszMenuName;
            public string lpszClassName;
            public IntPtr hIconSm;
        }

        [StructLayout(LayoutKind.Sequential)]
        private struct MSG
        {
            public IntPtr hwnd;
            public uint message;
            public IntPtr wParam;
            public IntPtr lParam;
            public uint time;
            public int pt_x;
            public int pt_y;
        }

        [StructLayout(LayoutKind.Sequential)]
        private struct RECT
        {
            public int Left;
            public int Top;
            public int Right;
            public int Bottom;
        }

        [DllImport("kernel32.dll", CharSet = CharSet.Unicode)]
        private static extern IntPtr GetModuleHandleW(string? lpModuleName);

        [DllImport("user32.dll", CharSet = CharSet.Unicode)]
        private static extern ushort RegisterClassExW(ref WNDCLASSEXW lpwcx);

        [DllImport("user32.dll", CharSet = CharSet.Unicode)]
        private static extern IntPtr CreateWindowExW(
            uint dwExStyle,
            string lpClassName,
            string lpWindowName,
            uint dwStyle,
            int x,
            int y,
            int nWidth,
            int nHeight,
            IntPtr hWndParent,
            IntPtr hMenu,
            IntPtr hInstance,
            IntPtr lpParam);

        [DllImport("user32.dll")]
        private static extern IntPtr DefWindowProcW(IntPtr hWnd, uint msg, IntPtr wParam, IntPtr lParam);

        [DllImport("user32.dll")]
        private static extern int GetMessageW(out MSG lpMsg, IntPtr hWnd, uint wMsgFilterMin, uint wMsgFilterMax);

        [DllImport("user32.dll")]
        private static extern bool TranslateMessage(ref MSG lpMsg);

        [DllImport("user32.dll")]
        private static extern IntPtr DispatchMessageW(ref MSG lpMsg);

        [DllImport("user32.dll")]
        private static extern bool PostMessageW(IntPtr hWnd, uint msg, IntPtr wParam, IntPtr lParam);

        [DllImport("user32.dll")]
        private static extern void PostQuitMessage(int nExitCode);

        [DllImport("user32.dll")]
        private static extern bool ShowWindow(IntPtr hWnd, int nCmdShow);

        [DllImport("user32.dll")]
        private static extern bool SetForegroundWindow(IntPtr hWnd);

        [DllImport("user32.dll")]
        private static extern bool GetClientRect(IntPtr hWnd, out RECT lpRect);

        [DllImport("user32.dll")]
        private static extern bool DestroyWindow(IntPtr hWnd);

        #endregion
    }
}
