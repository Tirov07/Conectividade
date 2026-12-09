using System.Text;
using System.Text.Json;
using System.Threading.Tasks;

namespace ConectividadeHost;

/// <summary>
/// Implementa o protocolo de Native Messaging do Chrome sobre stdin/stdout.
///
/// Cada mensagem é precedida por 4 bytes (uint32, byte order nativo da máquina =
/// little-endian no Windows) com o tamanho em bytes do JSON UTF-8 que vem a
/// seguir. Referência: documentação oficial de Native Messaging do Chrome.
/// </summary>
public static class NativeMessaging
{
    private static readonly Stream StdIn = Console.OpenStandardInput();
    private static readonly Stream StdOut = Console.OpenStandardOutput();
    private static readonly object WriteLock = new();

    /// <summary>
    /// Lê uma mensagem do Chrome. Retorna null quando o stream fecha
    /// (Chrome encerrou a extensão/host).
    /// </summary>
    public static JsonElement? ReadMessage()
    {
        var lengthBytes = ReadExactly(4);
        if (lengthBytes == null) return null;

        uint length = BitConverter.ToUInt32(lengthBytes, 0);
        if (length == 0) return null;

        var payload = ReadExactly((int)length);
        if (payload == null) return null;

        var json = Encoding.UTF8.GetString(payload);
        using var doc = JsonDocument.Parse(json);
        return doc.RootElement.Clone();
    }

    /// <summary>
    /// Envia um objeto como mensagem JSON para o Chrome.
    ///
    /// IMPORTANTE: a escrita tem TIMEOUT. Se o Chrome parar de ler o stdout
    /// (ex.: o service worker do MV3 hibernou mas o Chrome ainda não fechou o
    /// pipe), o buffer do pipe enche e StdOut.Write BLOQUEIA para sempre,
    /// segurando o WriteLock — o host fica vivo mas travado (só matando resolve).
    /// Com timeout, a escrita falha de forma controlada (lança TimeoutException)
    /// e o chamador trata (devolve erro ao SGA / encerra), em vez de pendurar.
    /// </summary>
    public static void WriteMessage(object message)
    {
        var json = JsonSerializer.Serialize(message);
        var payload = Encoding.UTF8.GetBytes(json);
        var lengthBytes = BitConverter.GetBytes((uint)payload.Length);

        lock (WriteLock)
        {
            // Escreve numa task para poder aplicar timeout na escrita no pipe.
            var tarefa = Task.Run(() =>
            {
                StdOut.Write(lengthBytes, 0, 4);
                StdOut.Write(payload, 0, payload.Length);
                StdOut.Flush();
            });

            if (!tarefa.Wait(TimeSpan.FromSeconds(10)))
            {
                // O Chrome não está drenando o stdout: canal morto/travado.
                throw new TimeoutException(
                    "Timeout ao escrever no stdout (Chrome não está lendo; canal possivelmente morto).");
            }

            // Propaga exceção real da escrita (ex.: pipe quebrado), se houver.
            if (tarefa.IsFaulted && tarefa.Exception != null)
                throw tarefa.Exception.GetBaseException();
        }
    }

    private static byte[]? ReadExactly(int count)
    {
        var buffer = new byte[count];
        int read = 0;
        while (read < count)
        {
            int n = StdIn.Read(buffer, read, count - read);
            if (n == 0) return null; // EOF
            read += n;
        }
        return buffer;
    }
}
