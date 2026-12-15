using System.Diagnostics;
using System.Runtime.InteropServices;

namespace Conectividade;

/// <summary>
/// Traz a janela do Chrome (ou Edge) para a frente quando uma operação começa,
/// para o cliente ver o overlay "Consultando…" mesmo que o navegador esteja
/// minimizado ou atrás do SGA.
///
/// Usa a API do Windows (user32). É best-effort e tolerante a falha: o Windows
/// restringe trazer janela à força (foreground lock) — nesses casos restauramos
/// a janela e pelo menos piscamos na barra de tarefas. A extensão também foca a
/// aba por conta própria (camada complementar).
///
/// Observação de build: este P/Invoke só existe no Windows. Todas as chamadas
/// ficam dentro de try/catch e checam OperatingSystem.IsWindows(), então a
/// validação em Linux (sandbox) não quebra — simplesmente não faz nada.
/// </summary>
internal static class JanelaWindows
{
    [DllImport("user32.dll")]
    private static extern bool SetForegroundWindow(nint hWnd);

    [DllImport("user32.dll")]
    private static extern bool ShowWindow(nint hWnd, int nCmdShow);

    [DllImport("user32.dll")]
    private static extern bool IsIconic(nint hWnd); // minimizada?

    [DllImport("user32.dll")]
    private static extern bool FlashWindow(nint hWnd, bool bInvert);

    [DllImport("user32.dll")]
    private static extern nint GetForegroundWindow();

    [DllImport("user32.dll", SetLastError = true)]
    private static extern uint GetWindowThreadProcessId(nint hWnd, out uint lpdwProcessId);

    [DllImport("kernel32.dll")]
    private static extern uint GetCurrentThreadId();

    [DllImport("user32.dll")]
    private static extern bool AttachThreadInput(uint idAttach, uint idAttachTo, bool fAttach);

    [DllImport("user32.dll")]
    private static extern bool BringWindowToTop(nint hWnd);

    [DllImport("user32.dll")]
    private static extern bool SetWindowPos(nint hWnd, nint hWndInsertAfter, int X, int Y, int cx, int cy, uint uFlags);

    [DllImport("user32.dll")]
    private static extern void keybd_event(byte bVk, byte bScan, uint dwFlags, nuint dwExtraInfo);

    private const int SW_RESTORE = 9;
    private const int SW_SHOW = 5;

    // SetWindowPos: topmost on/off para "pular" a janela à frente sem reordenar
    // a Z-order de forma permanente.
    private static readonly nint HWND_TOPMOST = new(-1);
    private static readonly nint HWND_NOTOPMOST = new(-2);
    private const uint SWP_NOMOVE = 0x0002;
    private const uint SWP_NOSIZE = 0x0001;
    private const uint SWP_SHOWWINDOW = 0x0040;

    private const byte VK_MENU = 0x12;          // tecla ALT
    private const uint KEYEVENTF_KEYUP = 0x0002;

    /// <summary>
    /// Traz a janela principal do primeiro processo "chrome" (ou "msedge")
    /// encontrado para a frente, contornando o "foreground lock" do Windows.
    ///
    /// O Windows IMPEDE um processo em segundo plano de roubar o foco de outra
    /// janela: um SetForegroundWindow "cru" nesse caso costuma apenas PISCAR o
    /// botão na barra de tarefas (laranja), sem trazer a janela à frente.
    /// Para contornar usamos a técnica consagrada:
    ///   1) AttachThreadInput: anexa a fila de input da nossa thread à da janela
    ///      que está em foco — assim o Windows trata o SetForegroundWindow como
    ///      se viesse da própria janela ativa e permite a troca;
    ///   2) um "toque" na tecla ALT, que reseta o foreground lock timer do
    ///      Windows e libera a troca de foco;
    ///   3) SetWindowPos TOPMOST/NOTOPMOST para empurrar a janela ao topo da
    ///      Z-order sem deixá-la fixada acima de tudo;
    ///   4) BringWindowToTop + SetForegroundWindow.
    /// É best-effort: em ambientes RemoteApp/RDP ou com políticas de foco o
    /// Windows ainda pode resistir — nesse caso resta o FlashWindow (piscar).
    /// </summary>
    public static void TrazerNavegadorParaFrente()
    {
        try
        {
            if (!OperatingSystem.IsWindows()) return;

            var alvo = EncontrarJanela("chrome") ?? EncontrarJanela("msedge");
            if (alvo == null || alvo.Value == nint.Zero) return;

            var h = alvo.Value;

            // Desminimiza se preciso.
            if (IsIconic(h)) ShowWindow(h, SW_RESTORE);
            else ShowWindow(h, SW_SHOW);

            // Se já está na frente, nada a fazer.
            if (GetForegroundWindow() == h) return;

            uint threadForeground = GetWindowThreadProcessId(GetForegroundWindow(), out _);
            uint threadAtual = GetCurrentThreadId();

            bool anexou = false;
            if (threadForeground != 0 && threadForeground != threadAtual)
                anexou = AttachThreadInput(threadAtual, threadForeground, true);

            try
            {
                // "Toque" na tecla ALT: destrava o foreground lock timer.
                keybd_event(VK_MENU, 0, 0, nuint.Zero);
                keybd_event(VK_MENU, 0, KEYEVENTF_KEYUP, nuint.Zero);

                // Empurra ao topo da Z-order (topmost on, depois off).
                SetWindowPos(h, HWND_TOPMOST, 0, 0, 0, 0, SWP_NOMOVE | SWP_NOSIZE | SWP_SHOWWINDOW);
                SetWindowPos(h, HWND_NOTOPMOST, 0, 0, 0, 0, SWP_NOMOVE | SWP_NOSIZE | SWP_SHOWWINDOW);

                BringWindowToTop(h);
                bool ok = SetForegroundWindow(h);

                // Se ainda não pegou, pisca na barra de tarefas (último recurso).
                if (!ok && GetForegroundWindow() != h)
                    FlashWindow(h, true);
            }
            finally
            {
                if (anexou)
                    AttachThreadInput(threadAtual, threadForeground, false);
            }
        }
        catch (Exception ex)
        {
            Log.Info($"Não foi possível trazer o navegador para frente: {ex.Message}");
        }
    }

    private static nint? EncontrarJanela(string nomeProcesso)
    {
        try
        {
            foreach (var p in Process.GetProcessesByName(nomeProcesso))
            {
                if (p.MainWindowHandle != nint.Zero)
                    return p.MainWindowHandle;
            }
        }
        catch { /* ignora */ }
        return null;
    }
}
