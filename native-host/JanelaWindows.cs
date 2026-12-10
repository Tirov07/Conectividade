using System.Diagnostics;
using System.Runtime.InteropServices;

namespace ConectividadeHost;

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

    private const int SW_RESTORE = 9;

    /// <summary>
    /// Traz a janela principal do primeiro processo "chrome" (ou "msedge")
    /// encontrado para a frente. Silencioso em qualquer erro.
    /// </summary>
    public static void TrazerNavegadorParaFrente()
    {
        try
        {
            if (!OperatingSystem.IsWindows()) return;

            var alvo = EncontrarJanela("chrome") ?? EncontrarJanela("msedge");
            if (alvo == null || alvo.Value == nint.Zero) return;

            var h = alvo.Value;
            if (IsIconic(h)) ShowWindow(h, SW_RESTORE); // desminimiza
            if (!SetForegroundWindow(h))
            {
                // O Windows pode recusar o foreground (foreground lock);
                // pelo menos pisca na barra de tarefas para chamar atenção.
                FlashWindow(h, true);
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
