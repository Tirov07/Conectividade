using System.Collections.Concurrent;
using System.Text.Json;
using System.Xml;
using System.Xml.Serialization;

namespace Conectividade;

/// <summary>
/// Native host da Conectividade Canadá.
///
/// Faz a ponte entre:
///   - o DISCO (pastas C:\sga\req e C:\sga\resp que o SGA usa), e
///   - a EXTENSÃO do Chrome (que executa a consulta na sessão logada).
///
/// Loop principal:
///   1. Um FileSystemWatcher vigia C:\sga\req por novos arquivos *.xml.
///   2. Para cada envio (Operacao 6), extrai placa/chassi/renavam e manda
///      { tipo:"consultar_selagem", id, placa, ... } para a extensão.
///   3. A extensão responde { tipo:"resultado_selagem", id, status, dados }.
///   4. Monta o ConsultaSelagemResposta e grava o XML em C:\sga\resp.
///
/// A comunicação com a extensão usa Native Messaging (stdin/stdout). O Chrome
/// inicia este processo automaticamente quando a extensão chama
/// connectNative(); não é necessário "abrir" nada.
/// </summary>
public static class Program
{
    // Pastas padrão. Podem ser sobrescritas por variáveis de ambiente
    // Versão do host (acompanha a versão da extensão). Atualize junto com o
    // manifest.json ao liberar uma nova build.
    private const string VersaoHost = "0.8.0";

    // Trazer a janela do navegador para a frente ao iniciar cada operação?
    // false (padrão) = roda em segundo plano, NÃO rouba o foco (o usuário pode
    //                  deixar consultando numa guia e usar outra).
    // true           = traz o Chrome/Edge para a frente (mostra o overlay).
    // Deve ficar coerente com TRAZER_PARA_FRENTE do background.js da extensão.
    // static readonly (não const) de propósito: com const=false o compilador
    // marcaria a chamada como "código inacessível" (CS0162). Como readonly, a
    // flag funciona igual e sem warning.
    private static readonly bool TrazerNavegadorParaFrente = true;

    // CONECT_REQ_DIR / CONECT_RESP_DIR (útil para testes).
    private static readonly string ReqDir =
        Environment.GetEnvironmentVariable("CONECT_REQ_DIR") ?? @"C:\sga\req";
    private static readonly string RespDir =
        Environment.GetEnvironmentVariable("CONECT_RESP_DIR") ?? @"C:\sga\resp";

    // Pedidos aguardando resposta da extensão: id -> arquivo de origem.
    private static readonly ConcurrentDictionary<string, PedidoPendente> Pendentes = new();

    // Referência ESTÁTICA do watcher: precisa viver pelo tempo TODO do processo.
    // Se ficar só numa variável local de IniciarWatcher(), o GC coleta o objeto
    // depois que o método retorna e o FileSystemWatcher PARA de disparar eventos
    // — era exatamente isso que fazia a 2ª consulta não ser detectada (o host só
    // pegava o próximo req quando reiniciava e revarria a pasta).
    private static FileSystemWatcher? _watcher;

    // Arquivos de envio em processamento (dedupe do watcher / sobrescritas).
    // chave = caminho completo do arquivo em C:\sga\req; valor = quando começou.
    // Se um pedido travar (extensão morreu, etc.), destravamos após este tempo.
    private static readonly ConcurrentDictionary<string, DateTime> EmProcessamento = new();
    // Tempo de "destravamento" de segurança: só reprocessa um mesmo arquivo se
    // ele ficou preso além disto (ex.: host travou). Precisa ser MAIOR que o
    // pior lote possível (Op. 13 com ~500 placas × ~10s ≈ 83 min), senão o
    // watcher poderia re-enfileirar o lote no meio e causar retrabalho enorme.
    private static readonly TimeSpan TempoMaxProcessamento = TimeSpan.FromHours(3);

    // Fila de arquivos de envio a processar, UM DE CADA VEZ. A extensão só faz
    // uma consulta por vez (mesma aba do Chrome), então serializamos aqui.
    private static readonly BlockingCollection<string> FilaEnvios = new();
    // Espelho dos caminhos atualmente na fila (para dedupe barato e seguro ao
    // enfileirar; BlockingCollection não tem um Contains concorrente seguro).
    private static readonly ConcurrentDictionary<string, byte> NaFila = new();

    // Handshake: a thread da fila só começa a processar DEPOIS que a extensão
    // confirma que está viva (responde "pong" ao nosso "ping"). Isso evita o
    // travamento de um arquivo que já estava na pasta quando o host subiu (o
    // Chrome acabou de iniciar o host e a extensão ainda não estava pronta).
    private static readonly ManualResetEventSlim ExtensaoPronta = new(false);

    // Sincroniza a espera da resposta da extensão para o pedido atual.
    private static readonly object RespostaLock = new();
    private static ResultadoConsulta? RespostaBrutaAtual;
    private static ManualResetEventSlim? SinalResposta;

    // Arquivos processados há pouco: usado para ignorar eventos "fantasma" do
    // watcher que chegam logo depois de deletarmos o arquivo de requisição
    // (o próprio delete/escrita pode gerar um evento Changed atrasado).
    // chave = caminho; valor = quando terminamos de processar.
    private static readonly ConcurrentDictionary<string, DateTime> ProcessadosRecentemente = new();
    private static readonly TimeSpan PeriodoDeGraca = TimeSpan.FromSeconds(5);

    public static void Main()
    {
        Log.Info($"Native host iniciado. v{VersaoHost} REQ={ReqDir} RESP={RespDir}");

        Directory.CreateDirectory(ReqDir);
        Directory.CreateDirectory(RespDir);

        IniciarWatcher();

        // Rede de segurança: além do FileSystemWatcher, varre a pasta a cada
        // poucos segundos e enfileira o que achar. O FileSystemWatcher é
        // notoriamente não-confiável (some com GC, falha em pastas de rede/SMB,
        // perde eventos sob carga). Como o host DELETA o req após processar e o
        // EnfileirarEnvio/ProcessarEnvio fazem dedupe, varrer repetidamente é
        // seguro: um arquivo só é processado uma vez. Isto garante que nenhuma
        // consulta fique presa esperando o host reiniciar.
        var poller = new Thread(PollingPastaReq) { IsBackground = true };
        poller.Start();

        // Thread que consome a fila e processa um envio por vez.
        var consumidora = new Thread(ConsumirFila) { IsBackground = true };
        consumidora.Start();

        // Handshake: pergunta à extensão se está pronta. Ela responde "pong"
        // (ver TratarMensagemDaExtensao), que libera a thread da fila. Como a
        // extensão é quem iniciou este host, ela já existe; o ping garante que
        // o canal e o listener estão prontos antes de mandar qualquer consulta.
        try { NativeMessaging.WriteMessage(new { tipo = "ping" }); }
        catch (Exception ex) { Log.Error($"Falha ao enviar ping inicial: {ex.Message}"); }

        // Enfileira arquivos que já estavam na pasta antes de abrir. Eles ficam
        // na fila aguardando o "pong" (a thread consumidora só processa depois).
        foreach (var arquivo in Directory.GetFiles(ReqDir, "*.xml"))
        {
            Log.Info($"Arquivo pendente encontrado na inicialização: {Path.GetFileName(arquivo)}");
            EnfileirarEnvio(arquivo);
        }

        // Loop de leitura das mensagens da extensão (bloqueante até o Chrome
        // fechar o stream).
        while (true)
        {
            JsonElement? msg;
            try
            {
                msg = NativeMessaging.ReadMessage();
            }
            catch (Exception ex)
            {
                Log.Error($"Erro ao ler mensagem da extensão: {ex.Message}");
                break;
            }

            if (msg == null)
            {
                Log.Info("Stream da extensão fechado. Encerrando host.");
                break;
            }

            try
            {
                TratarMensagemDaExtensao(msg.Value);
            }
            catch (Exception ex)
            {
                Log.Error($"Erro ao tratar mensagem: {ex.Message}");
            }
        }
    }

    // ---- Watcher das pastas -------------------------------------------------

    private static void IniciarWatcher()
    {
        var watcher = new FileSystemWatcher(ReqDir, "*.xml")
        {
            NotifyFilter = NotifyFilters.FileName | NotifyFilters.LastWrite | NotifyFilters.Size,
            EnableRaisingEvents = true
        };

        // O SGA grava sempre <USUARIO>.XML (ex.: ADM.XML, "Vitor Romagnoli.xml").
        // Dependendo de como ele escreve, o watcher pode disparar Created
        // (arquivo novo) OU Changed (sobrescrita de um arquivo de mesmo nome).
        // Tratamos os dois — e também Renamed, porque muitos apps gravam num
        // temporário e RENOMEIAM para o nome final (aí só vem Renamed).
        watcher.Created += (_, e) => EnfileirarEnvio(e.FullPath);
        watcher.Changed += (_, e) => EnfileirarEnvio(e.FullPath);
        watcher.Renamed += (_, e) => EnfileirarEnvio(e.FullPath);
        watcher.Error += (_, e) =>
        {
            // Se o watcher cair (buffer estourado, pasta recriada), recria.
            Log.Info($"Watcher reportou erro: {e.GetException()?.Message}. Recriando…");
            try { _watcher?.Dispose(); } catch { }
            IniciarWatcher();
        };

        // GUARDA numa referência estática: sem isto o GC coleta o watcher depois
        // que este método retorna e os eventos param de chegar (causa raiz do
        // "a 2ª consulta só funciona recarregando/reiniciando").
        _watcher = watcher;
    }

    // Varredura periódica da pasta req como rede de segurança (ver chamada em
    // Main). Enfileira qualquer *.xml presente; o dedupe de EnfileirarEnvio/
    // ProcessarEnvio evita processamento duplicado. Roda pelo tempo de vida do
    // processo.
    private static void PollingPastaReq()
    {
        while (true)
        {
            try
            {
                foreach (var arquivo in Directory.GetFiles(ReqDir, "*.xml"))
                    EnfileirarEnvio(arquivo);
            }
            catch (Exception ex)
            {
                Log.Error($"Polling da pasta req falhou: {ex.Message}");
            }
            Thread.Sleep(3000);
        }
    }

    /// <summary>
    /// Coloca um arquivo de envio na fila de processamento.
    ///
    /// Por que uma fila: a extensão só consegue fazer UMA consulta por vez
    /// (usa a mesma aba do Chrome). Quando o SGA grava dois arquivos quase
    /// juntos (ex.: ADM.xml e o temporário ADMTemp.xml), mandar os dois de uma
    /// vez à extensão fazia um deles dar timeout. A fila garante processamento
    /// sequencial: um pedido só começa quando o anterior termina.
    ///
    /// Também ignoramos arquivos temporários do SGA (ex.: *Temp.xml), que são
    /// apenas rascunhos enquanto ele escreve o arquivo real.
    /// </summary>
    private static void EnfileirarEnvio(string caminho)
    {
        var nome = Path.GetFileNameWithoutExtension(caminho);

        // Ignora o arquivo temporário do SGA (rascunho). O nome do arquivo
        // depende da versão do SGA (uma máquina usa UMA versão só):
        //   - SGA LOCAL:  <USUARIO>.xml  (temporário: <USUARIO>Temp.xml)
        //   - SGA NUVEM:  SGaCloud.xml   (temporário: SGaCloudTemp.xml)
        // O host é agnóstico ao nome (vigia qualquer *.xml e responde com o
        // mesmo nome); o filtro "termina em Temp" (case-insensitive) cobre os
        // temporários das duas versões.
        if (nome.EndsWith("Temp", StringComparison.OrdinalIgnoreCase))
        {
            Log.Info($"Ignorando arquivo temporário do SGA: {Path.GetFileName(caminho)}");
            return;
        }

        // IMPORTANTE: a pasta C:\sga\req é compartilhada com OUTROS recursos do
        // SGA (cadastro de empresa/usuário, integração SOAP, etc.). Esses XMLs
        // NÃO são da Conectividade e NÃO devem ser tocados por nós — senão o
        // host fica reprocessando-os a cada reinício (eles nunca são apagados
        // por nós) e ainda traz o Chrome à frente à toa. Só enfileiramos XMLs
        // cuja tag raiz é uma operação que a Conectividade conhece.
        if (!EhEnvioDaConectividade(caminho))
            return; // silencioso: é de outro sistema

        // Ignora eventos "fantasma" logo após um processamento (o próprio
        // delete/escrita gera um evento Changed atrasado para o mesmo nome).
        // MAS só suprimimos se o arquivo NÃO existe mais no disco: esse é o
        // caso do fantasma do delete. Se o arquivo EXISTE dentro do período de
        // graça, é um req NOVO e legítimo que o SGA acabou de gravar com o mesmo
        // nome — caso típico do encadeamento Op.17 -> Op.13 (o SGA grava a 13
        // logo após receber a resposta da 17, no mesmo arquivo do usuário).
        // Suprimir aqui faria o host DESCARTAR a Op.13. Por isso: só ignora
        // fantasma quando o arquivo sumiu.
        var agora = DateTime.UtcNow;
        if (ProcessadosRecentemente.TryGetValue(caminho, out var quando)
            && agora - quando < PeriodoDeGraca
            && !File.Exists(caminho))
        {
            return;
        }

        // Já está em processamento ou já na fila para este mesmo arquivo? Com o
        // polling de segurança varrendo a cada 3s, isto evita empilhar o mesmo
        // arquivo várias vezes na fila enquanto ele é processado.
        if (EmProcessamento.ContainsKey(caminho) || NaFila.ContainsKey(caminho))
            return;

        // Limpeza leve: remove entradas de período de graça já vencidas.
        foreach (var kv in ProcessadosRecentemente)
            if (agora - kv.Value > PeriodoDeGraca)
                ProcessadosRecentemente.TryRemove(kv.Key, out _);

        NaFila[caminho] = 1;
        FilaEnvios.Add(caminho);
    }

    // Tags raiz dos XMLs que a Conectividade processa (tudo que não for isto
    // é de outro recurso do SGA que usa a mesma pasta — ignoramos).
    private static readonly HashSet<string> RaizesConhecidas = new(StringComparer.OrdinalIgnoreCase)
    {
        "ConsultaSelagemEnvio",          // Op. 6
        "ConsultaLotePlacasEnvio",       // Op. 13
        "InformarSelagemEnvio",          // Op. 3
        "InformarEnsaioEnvio",           // Op. 5
        "ConsultaVeiculoDocumentoEnvio"  // Op. 17 (veículos por CNPJ/CPF)
    };

    /// <summary>
    /// Lê só a tag raiz do XML e diz se é um envio da Conectividade. Tolerante:
    /// se não conseguir ler (arquivo sendo escrito, inválido), retorna false
    /// para não tocar em arquivo que não é nosso.
    /// </summary>
    private static bool EhEnvioDaConectividade(string caminho)
    {
        try
        {
            using var reader = XmlReader.Create(caminho, new XmlReaderSettings { IgnoreComments = true, IgnoreWhitespace = true });
            while (reader.Read())
            {
                if (reader.NodeType == XmlNodeType.Element)
                    return RaizesConhecidas.Contains(reader.LocalName);
            }
        }
        catch { /* arquivo sendo escrito / inválido: não é pra nós agora */ }
        return false;
    }

    // ---- Consumidor da fila: processa um envio de cada vez ------------------

    private static void ConsumirFila()
    {
        // Espera a extensão confirmar que está pronta (pong) antes de processar
        // o primeiro item. Se o pong não vier em 30s (ex.: extensão travada),
        // segue mesmo assim para não deixar a fila parada para sempre — o
        // pedido terá seu próprio timeout e devolverá erro ao SGA.
        if (!ExtensaoPronta.Wait(TimeSpan.FromSeconds(30)))
            Log.Error("Extensão não confirmou 'pong' em 30s; processando a fila mesmo assim.");

        foreach (var caminho in FilaEnvios.GetConsumingEnumerable())
        {
            // Saiu da fila: libera o espelho de dedupe (o EmProcessamento passa
            // a ser a trava enquanto este item é processado).
            NaFila.TryRemove(caminho, out _);
            try
            {
                ProcessarEnvio(caminho);
            }
            catch (Exception ex)
            {
                Log.Error($"Erro ao processar '{caminho}': {ex.Message}");
            }
        }
    }

    // ---- Processa um arquivo de envio (C:\sga\req) --------------------------
    // Roda na thread da fila. É BLOQUEANTE: envia o pedido à extensão e espera
    // a resposta (ou timeout) antes de retornar, garantindo que o próximo item
    // da fila só comece depois que este terminar.

    private static void ProcessarEnvio(string caminho)
    {
        // Dedupe: o watcher pode disparar Created + Changed para o mesmo arquivo.
        var agora = DateTime.UtcNow;
        if (!EmProcessamento.TryAdd(caminho, agora))
        {
            if (EmProcessamento.TryGetValue(caminho, out var inicio)
                && agora - inicio < TempoMaxProcessamento)
            {
                Log.Info($"'{Path.GetFileName(caminho)}' já em processamento; ignorando disparo duplicado.");
                return;
            }
            Log.Error($"'{Path.GetFileName(caminho)}' estava preso; destravando e reprocessando.");
            EmProcessamento[caminho] = agora;
        }

        try
        {
            // O arquivo pode ter sido deletado entre o enfileiramento e agora
            // (ex.: evento duplicado após o delete do processamento anterior).
            if (!File.Exists(caminho))
            {
                return; // nada a fazer; sai em silêncio.
            }

            // Detecta a operação pela tag raiz do XML, sem assumir o tipo.
            int operacao;
            string rootTag;
            try
            {
                EsperarArquivoLiberar(caminho);
                (operacao, rootTag) = DetectarOperacao(caminho);
            }
            catch (FileNotFoundException)
            {
                return; // sumiu no meio do caminho; ignora sem poluir o log.
            }
            catch (Exception ex)
            {
                Log.Error($"Falha ao ler envio '{caminho}': {ex.Message}");
                return;
            }

            // Traz o Chrome/Edge para a frente para o cliente ver o overlay
            // "Consultando…". DESLIGADO por padrão (TrazerNavegadorParaFrente):
            // assim a consulta roda em segundo plano e NÃO rouba o foco — o
            // usuário pode deixar consultando numa guia e usar outra. Para
            // reativar o comportamento antigo, mude TrazerNavegadorParaFrente
            // para true. (A extensão tem a flag equivalente TRAZER_PARA_FRENTE.)
            if (TrazerNavegadorParaFrente)
                JanelaWindows.TrazerNavegadorParaFrente();

            // Roteia por operação.
            if (rootTag == "ConsultaLotePlacasEnvio" || operacao == 13)
            {
                ProcessarLote(caminho);
            }
            else if (rootTag == "InformarSelagemEnvio" || operacao == 3)
            {
                ProcessarInformarSelagem(caminho);
            }
            else if (rootTag == "InformarEnsaioEnvio" || operacao == 5)
            {
                ProcessarInformarEnsaio(caminho);
            }
            else if (rootTag == "ConsultaSelagemEnvio" || operacao == 6)
            {
                ProcessarSelagem(caminho);
            }
            else if (rootTag == "ConsultaVeiculoDocumentoEnvio" || operacao == 17)
            {
                ProcessarConsultaVeiculoDocumento(caminho);
            }
            else
            {
                Log.Info($"Operação {operacao} (raiz '{rootTag}') ainda não implementada. Ignorando por ora.");
            }
        }
        finally
        {
            EmProcessamento.TryRemove(caminho, out _);
            // Marca o período de graça: eventos do watcher para este mesmo
            // arquivo nos próximos segundos (gerados pelo delete/escrita) serão
            // ignorados no EnfileirarEnvio.
            ProcessadosRecentemente[caminho] = DateTime.UtcNow;
        }
    }

    /// <summary>
    /// Descobre a operação e a tag raiz do XML sem assumir o tipo concreto.
    /// </summary>
    private static (int operacao, string rootTag) DetectarOperacao(string caminho)
    {
        var doc = new XmlDocument();
        doc.Load(caminho);
        var root = doc.DocumentElement?.LocalName ?? "";
        var opNós = doc.GetElementsByTagName("Operacao");
        int op = opNós.Count > 0 && int.TryParse((opNós[0]?.InnerText ?? "").Trim(), out var n) ? n : 0;
        return (op, root);
    }

    /// <summary>
    /// Consulta UMA placa via extensão e devolve o resultado (status + dados
    /// brutos em JSON). É o tijolo reutilizado tanto pela Op. 6 (uma placa)
    /// quanto pela Op. 13 (lote). BLOQUEANTE: espera a extensão responder.
    /// </summary>
    private static ResultadoConsulta ConsultarUmaPlaca(string placa, string renavam, string chassi, int timeoutSeg = 75)
    {
        var sinal = new ManualResetEventSlim(false);
        lock (RespostaLock)
        {
            RespostaBrutaAtual = null;
            SinalResposta = sinal;
        }

        var id = Guid.NewGuid().ToString("N");
        Pendentes[id] = new PedidoPendente { ArquivoOrigem = "", Placa = placa };

        try
        {
            NativeMessaging.WriteMessage(new
            {
                tipo = "consultar_selagem",
                id,
                placa = placa ?? "",
                chassi = chassi ?? "",
                renavam = renavam ?? ""
            });
        }
        catch (Exception ex)
        {
            // Falha ao enviar à extensão (canal travado/morto): não trava — devolve
            // erro e deixa o Chrome reiniciar o host na próxima conexão.
            Log.Error($"Falha ao enviar consulta à extensão: {ex.Message}");
            lock (RespostaLock) { SinalResposta = null; }
            Pendentes.TryRemove(id, out _);
            return new ResultadoConsulta
            {
                Status = false,
                Message = "Não foi possível falar com a extensão do Chrome. Recarregue a extensão e tente novamente."
            };
        }

        bool respondeu = sinal.Wait(TimeSpan.FromSeconds(timeoutSeg));

        ResultadoConsulta resultado;
        lock (RespostaLock)
        {
            SinalResposta = null;
            resultado = RespostaBrutaAtual ?? new ResultadoConsulta
            {
                Status = false,
                Message = "Tempo esgotado aguardando a resposta da consulta."
            };
        }
        Pendentes.TryRemove(id, out _);

        if (!respondeu)
            Log.Error($"Consulta da placa '{placa}' expirou sem resposta da extensão.");

        return resultado;
    }

    // ---- Operação 6: consulta de selagem (uma placa) ------------------------

    private static void ProcessarSelagem(string caminho)
    {
        var envio = LerEnvio(caminho);
        Log.Info($"Op.6 Selagem | {DescreverCriterios(envio)} ({Path.GetFileName(caminho)})");

        var r = ConsultarUmaPlaca(envio.Placa, envio.Renavam, envio.Chassi);

        var resposta = new ConsultaSelagemResposta { Status = r.Status, Message = LimitarMensagem(r.Message) };
        if (r.Status && r.Dados.HasValue)
            PreencherDados(resposta, r.Dados.Value);

        GravarResposta(resposta, new PedidoPendente { ArquivoOrigem = caminho, Placa = envio.Placa ?? "" });
    }

    // ---- Operação 17: consulta de veículos por documento (CNPJ/CPF) ---------
    // Envia o documento à extensão, que consulta /veiculos/consultar e devolve
    // a LISTA de veículos (placas) do proprietário. Grava
    // ConsultaVeiculoDocumentoResposta.
    private static void ProcessarConsultaVeiculoDocumento(string caminho)
    {
        var envio = LerConsultaVeiculoDocumento(caminho);
        Log.Info($"Op.17 Veículos por documento | Doc={envio.Proprietario.Documento} ({Path.GetFileName(caminho)})");

        var sinal = new ManualResetEventSlim(false);
        lock (RespostaLock)
        {
            RespostaBrutaAtual = null;
            SinalResposta = sinal;
        }

        var id = Guid.NewGuid().ToString("N");
        Pendentes[id] = new PedidoPendente { ArquivoOrigem = caminho, Placa = "" };

        try
        {
            NativeMessaging.WriteMessage(new
            {
                tipo = "consultar_veiculo_documento",
                id,
                documento = (envio.Proprietario.Documento ?? "").Trim(),
                url = (envio.Url ?? "").Trim()
            });
        }
        catch (Exception ex)
        {
            Log.Error($"Falha ao enviar Op.17 à extensão: {ex.Message}");
            lock (RespostaLock) { SinalResposta = null; }
            Pendentes.TryRemove(id, out _);
            GravarRespostaVeiculoDocumento(new ConsultaVeiculoDocumentoResposta
            {
                Status = false,
                Message = "NÃO FOI POSSÍVEL FALAR COM A EXTENSÃO DO CHROME. RECARREGUE A EXTENSÃO E TENTE NOVAMENTE."
            }, caminho);
            return;
        }

        // A tela lista todos os veículos do proprietário, PAGINADA (pode ter
        // dezenas de páginas — ex.: 218 veículos = 11 páginas). Tempo generoso.
        bool respondeu = sinal.Wait(TimeSpan.FromSeconds(175));

        ResultadoConsulta r;
        lock (RespostaLock)
        {
            SinalResposta = null;
            r = RespostaBrutaAtual ?? new ResultadoConsulta
            {
                Status = false,
                Message = "Tempo esgotado aguardando a resposta da consulta de veículos por documento."
            };
        }
        Pendentes.TryRemove(id, out _);
        if (!respondeu)
            Log.Error($"Op.17 (doc '{envio.Proprietario.Documento}') expirou sem resposta da extensão.");

        var resposta = new ConsultaVeiculoDocumentoResposta
        {
            Status = r.Status,
            Message = LimitarMensagem(r.Message),
            Proprietario = new ProprietarioDto { Documento = envio.Proprietario.Documento ?? "" }
        };
        if (r.Status && r.Dados.HasValue)
            PreencherVeiculosDocumento(resposta, r.Dados.Value);

        GravarRespostaVeiculoDocumento(resposta, caminho);
    }

    // Lê o XML ConsultaVeiculoDocumentoEnvio (tolerante a namespace/case).
    private static ConsultaVeiculoDocumentoEnvio LerConsultaVeiculoDocumento(string caminho)
    {
        var doc = new XmlDocument();
        doc.Load(caminho);

        string Pegar(string nomeLocal)
        {
            var nós = doc.GetElementsByTagName(nomeLocal);
            return nós.Count > 0 ? (nós[0]?.InnerText ?? "").Trim() : "";
        }
        int PegarInt(string nomeLocal) => int.TryParse(Pegar(nomeLocal), out var n) ? n : 0;

        return new ConsultaVeiculoDocumentoEnvio
        {
            Operacao = PegarInt("Operacao"),
            Url = Pegar("Url"),
            Proprietario = new ProprietarioDto { Documento = Pegar("Documento") }
        };
    }

    // Preenche a lista de veículos a partir do JSON que a extensão devolveu.
    // Espera dados = { veiculos: [ { placa, renavam, chassi, marca, modelo, ano }, ... ] }.
    private static void PreencherVeiculosDocumento(ConsultaVeiculoDocumentoResposta r, JsonElement d)
    {
        if (!d.TryGetProperty("veiculos", out var lista) || lista.ValueKind != JsonValueKind.Array)
            return;

        foreach (var v in lista.EnumerateArray())
        {
            r.Veiculos.Add(new VeiculoDocumentoDto
            {
                Placa = S(v, "placa"),
                Renavam = S(v, "renavam"),
                Chassi = S(v, "chassi")
            });
        }
    }

    // Grava o XML de resposta da Op.17 (mesmo nome de arquivo do envio).
    private static void GravarRespostaVeiculoDocumento(ConsultaVeiculoDocumentoResposta resposta, string caminhoOrigem)
    {
        var destino = Path.Combine(RespDir, Path.GetFileName(caminhoOrigem));
        try
        {
            Serializar(resposta, destino);
            Log.Info($"Resposta Op.17 gravada: {destino} (STATUS={resposta.Status} | {resposta.Veiculos.Count} veículo(s) | {resposta.Message})");
            try { File.Delete(caminhoOrigem); } catch { /* best-effort */ }
        }
        catch (Exception ex)
        {
            Log.Error($"Falha ao gravar resposta Op.17 '{destino}': {ex.Message}");
        }
    }

    // ---- Operação 3: informar selagem (ESCRITA) -----------------------------

    private static void ProcessarInformarSelagem(string caminho)
    {
        var envio = LerInformarSelagem(caminho);
        Log.Info($"Op.3 Informar Selagem | Placa={envio.Veiculo.Placa} GRU={envio.Selagem.GRUSelagem} " +
                 $"Instr={envio.Equipamento.Marca}/{envio.Equipamento.Modelo} ({Path.GetFileName(caminho)})");

        // Separa os selos (cada selo = 3 dígitos de tipo + número) para a
        // extensão receber já estruturado e só preencher os campos.
        var plasticos = SepararSelos(envio.Selagem.SelosPlasticos);
        var adesivos = SepararSelos(envio.Selagem.SelosAdesivos);

        // Monta o pedido à extensão. A extensão preenche a tela e (por ora, em
        // modo seguro) PARA antes de enviar — veja ENVIAR_AUTOMATICO no content.js.
        var sinal = new ManualResetEventSlim(false);
        lock (RespostaLock)
        {
            RespostaBrutaAtual = null;
            SinalResposta = sinal;
        }

        var id = Guid.NewGuid().ToString("N");
        Pendentes[id] = new PedidoPendente { ArquivoOrigem = caminho, Placa = envio.Veiculo.Placa };

        try
        {
        NativeMessaging.WriteMessage(new
        {
            tipo = "informar_selagem",
            id,
            veiculo = new
            {
                placa = envio.Veiculo.Placa,
                renavam = envio.Veiculo.Renavam,
                chassi = envio.Veiculo.Chassi,
                pneu = envio.Veiculo.Pneu,
                aro = envio.Veiculo.Aro
            },
            equipamento = new
            {
                nroSerie = envio.Equipamento.NroSerie,
                marca = envio.Equipamento.Marca,
                modelo = envio.Equipamento.Modelo,
                constK = envio.Equipamento.ConstK,
                tipoRegistro = envio.Equipamento.TipoRegistro,
                escalaVelocidade = envio.Equipamento.EscalaVelocidade,
                anoInstrumento = AnoValidoOuVazio(envio.Equipamento.AnoInstrumento),
                pam = envio.Equipamento.PAM
            },
            selagem = new
            {
                gru = envio.Selagem.GRUSelagem,
                velocidade = envio.Selagem.Velocidade,
                selosPlasticos = plasticos,
                selosAdesivos = adesivos,
                seloPlasticoCaixaSensor = (envio.Selagem.SeloPlasticoCaixaSensor ?? "").Trim()
            }
        });
        }
        catch (Exception ex)
        {
            Log.Error($"Falha ao enviar Op.3 à extensão: {ex.Message}");
            lock (RespostaLock) { SinalResposta = null; }
            Pendentes.TryRemove(id, out _);
            GravarRespostaInformar(new InformarSelagemResposta
            {
                Status = false,
                Message = "NÃO FOI POSSÍVEL FALAR COM A EXTENSÃO DO CHROME. RECARREGUE A EXTENSÃO E TENTE NOVAMENTE."
            }, caminho);
            return;
        }
        Log.Info($"Op.3 pedido {id} enviado à extensão (plásticos={plasticos.Count}, adesivos={adesivos.Count}).");

        bool respondeu = sinal.Wait(TimeSpan.FromSeconds(120));

        ResultadoConsulta r;
        lock (RespostaLock)
        {
            SinalResposta = null;
            r = RespostaBrutaAtual ?? new ResultadoConsulta
            {
                Status = false,
                Message = "Tempo esgotado aguardando a resposta da informação de selagem."
            };
        }
        Pendentes.TryRemove(id, out _);
        if (!respondeu) Log.Error($"Op.3 pedido {id} expirou sem resposta da extensão.");

        var protocolo = (r.Protocolo ?? "").Trim();
        var mensagem = (r.Message ?? "").ToUpperInvariant();
        // Situação: a tela de envio NÃO expõe a situação (confirmado no HTML
        // real), então a extensão manda vazio. A SITUAÇÃO REAL ("Ativa",
        // "Aguardando análise", etc.) vem da CONSULTA encadeada logo abaixo.
        var situacao = (r.Situacao ?? "").Trim();

        // Consulta encadeada (só no SUCESSO) para situação/protocolo CONFIRMADOS.
        // É feita AGORA (após remover o id do informar dos Pendentes), na mesma
        // thread da fila — mesmo mecanismo que a Op.13 já usa em loop, portanto
        // seguro. Timeout curto (40s): a sessão está "quente" e a consulta tende
        // a ser rápida; e o resultado é NÃO-FATAL — se a consulta falhar/der
        // timeout, mantemos a situação/protocolo que já temos (não transformamos
        // um informar bem-sucedido em erro).
        if (r.Status)
        {
            try
            {
                var rc = ConsultarUmaPlaca(envio.Veiculo.Placa, envio.Veiculo.Renavam, envio.Veiculo.Chassi, timeoutSeg: 40);
                if (rc.Status && rc.Dados.HasValue
                    && rc.Dados.Value.TryGetProperty("selagem", out var selC))
                {
                    var sitReal = S(selC, "situacao");
                    if (!string.IsNullOrWhiteSpace(sitReal)) situacao = sitReal.Trim();

                    var protReal = S(selC, "protocolo");
                    // Só substitui o protocolo se a consulta trouxe um e o
                    // informar não tinha (o do informar é a fonte primária).
                    if (protocolo.Length == 0 && !string.IsNullOrWhiteSpace(protReal))
                        protocolo = protReal.Trim();
                }
                else
                {
                    Log.Info("Op.3: consulta pós-informar não trouxe situação; mantendo o valor atual.");
                }
            }
            catch (Exception ex)
            {
                Log.Info($"Op.3: consulta pós-informar falhou ({ex.Message}); mantendo situação/protocolo atuais.");
            }

            // Fallback explícito: se a consulta não trouxe a situação (falha/
            // timeout/selagem ainda não indexada), assume "Ativa" — estado mais
            // provável de uma selagem recém-informada. Registramos no log que
            // foi fallback, para rastreabilidade (não é o valor confirmado).
            if (string.IsNullOrWhiteSpace(situacao))
            {
                situacao = "Ativa";
                Log.Info("Op.3: situação não obtida pela consulta; usando fallback 'Ativa'.");
            }
        }

        // No SUCESSO, o SGA antigo anexa o número do protocolo ao final da
        // Message, no formato "...SUCESSO.PROTOCOLO: <numero>". Replicamos isso
        // (sem duplicar, caso a Message já contenha "PROTOCOLO"). Garantimos um
        // "." separando o texto do "PROTOCOLO:" (o padrão antigo é colado:
        // "SUCESSO.PROTOCOLO: ...").
        if (r.Status && protocolo.Length > 0 && !mensagem.Contains("PROTOCOLO"))
        {
            var baseMsg = mensagem.TrimEnd();
            if (!baseMsg.EndsWith(".")) baseMsg += ".";
            mensagem = $"{baseMsg}PROTOCOLO: {protocolo}";
        }

        // Retorno no formato InformarSelagemResposta. No sucesso inclui
        // Protocolo e Situacao (situação REAL obtida pela consulta encadeada);
        // no erro, apenas STATUS + Message.
        var resposta = new InformarSelagemResposta
        {
            Status = r.Status,
            Protocolo = protocolo,
            Situacao = situacao,
            Message = LimitarMensagem(mensagem)
        };
        Log.Info($"Op.3 resposta montada: STATUS={resposta.Status} Protocolo={protocolo} Situacao={situacao}");
        GravarRespostaInformar(resposta, caminho);
    }

    private static void GravarRespostaInformar(InformarSelagemResposta resposta, string caminhoOrigem)
    {
        var destino = Path.Combine(RespDir, Path.GetFileName(caminhoOrigem));
        try
        {
            SerializarXml(typeof(InformarSelagemResposta), resposta, destino);
            Log.Info($"Resposta Op.3 gravada: {destino} (STATUS={resposta.Status} | {resposta.Message})");
            try { File.Delete(caminhoOrigem); } catch { /* best-effort */ }
        }
        catch (Exception ex)
        {
            Log.Error($"Falha ao gravar resposta Op.3 '{destino}': {ex.Message}");
        }
    }

    // ---- Operação 5: informar ensaio (ESCRITA) ------------------------------
    // Informa o laudo/resultado do ensaio de uma selagem existente (pelo
    // Protocolo). Espelha a Op.3: envia o pedido à extensão, espera a resposta
    // (modo seguro por padrão) e grava InformarEnsaioResposta (STATUS+Message).

    private static void ProcessarInformarEnsaio(string caminho)
    {
        var envio = LerInformarEnsaio(caminho);
        Log.Info($"Op.5 Informar Ensaio | Protocolo={envio.Selagem.Protocolo} Placa={envio.Veiculo.Placa} " +
                 $"DataEnsaio={envio.Ensaio.DataEnsaio} VelMax={envio.Ensaio.VelMaxEnsaio} " +
                 $"Padrao={envio.Ensaio.PadraoUtilizado} ({Path.GetFileName(caminho)})");

        var sinal = new ManualResetEventSlim(false);
        lock (RespostaLock)
        {
            RespostaBrutaAtual = null;
            SinalResposta = sinal;
        }

        var id = Guid.NewGuid().ToString("N");
        Pendentes[id] = new PedidoPendente { ArquivoOrigem = caminho, Placa = envio.Veiculo.Placa };

        try
        {
        NativeMessaging.WriteMessage(new
        {
            tipo = "informar_ensaio",
            id,
            url = envio.Url,
            selagem = new
            {
                protocolo = envio.Selagem.Protocolo
            },
            ensaio = new
            {
                dataEnsaio = envio.Ensaio.DataEnsaio,
                velMax = envio.Ensaio.VelMaxEnsaio,
                padraoUtilizado = envio.Ensaio.PadraoUtilizado
            },
            veiculo = new
            {
                placa = envio.Veiculo.Placa,
                renavam = envio.Veiculo.Renavam
            }
        });
        }
        catch (Exception ex)
        {
            Log.Error($"Falha ao enviar Op.5 à extensão: {ex.Message}");
            lock (RespostaLock) { SinalResposta = null; }
            Pendentes.TryRemove(id, out _);
            GravarRespostaEnsaio(new InformarEnsaioResposta
            {
                Status = false,
                Message = "NÃO FOI POSSÍVEL FALAR COM A EXTENSÃO DO CHROME. RECARREGUE A EXTENSÃO E TENTE NOVAMENTE."
            }, caminho);
            return;
        }
        Log.Info($"Op.5 pedido {id} enviado à extensão.");

        bool respondeu = sinal.Wait(TimeSpan.FromSeconds(120));

        ResultadoConsulta r;
        lock (RespostaLock)
        {
            SinalResposta = null;
            r = RespostaBrutaAtual ?? new ResultadoConsulta
            {
                Status = false,
                Message = "Tempo esgotado aguardando a resposta da informação de ensaio."
            };
        }
        Pendentes.TryRemove(id, out _);
        if (!respondeu) Log.Error($"Op.5 pedido {id} expirou sem resposta da extensão.");

        // Retorno InformarEnsaioResposta: só STATUS + Message (em MAIÚSCULAS).
        // A mensagem é a ESPECÍFICA que a extensão detectou (não a genérica do
        // app antigo).
        var resposta = new InformarEnsaioResposta
        {
            Status = r.Status,
            Message = LimitarMensagem((r.Message ?? "").ToUpperInvariant())
        };
        GravarRespostaEnsaio(resposta, caminho);
    }

    private static void GravarRespostaEnsaio(InformarEnsaioResposta resposta, string caminhoOrigem)
    {
        var destino = Path.Combine(RespDir, Path.GetFileName(caminhoOrigem));
        try
        {
            SerializarXml(typeof(InformarEnsaioResposta), resposta, destino);
            Log.Info($"Resposta Op.5 gravada: {destino} (STATUS={resposta.Status} | {resposta.Message})");
            try { File.Delete(caminhoOrigem); } catch { /* best-effort */ }
        }
        catch (Exception ex)
        {
            Log.Error($"Falha ao gravar resposta Op.5 '{destino}': {ex.Message}");
        }
    }

    /// <summary>
    /// Lê o XML InformarEnsaioEnvio de forma tolerante ao formato legado do SGA.
    /// </summary>
    private static InformarEnsaioEnvio LerInformarEnsaio(string caminho)
    {
        var doc = new XmlDocument();
        doc.Load(caminho);

        string P(string nomeLocal)
        {
            var ns = doc.GetElementsByTagName(nomeLocal);
            return ns.Count > 0 ? (ns[0]?.InnerText ?? "").Trim() : "";
        }

        return new InformarEnsaioEnvio
        {
            Operacao = 5,
            Url = P("Url"),
            UrlDownload = P("UrlDownload"),
            Selagem = { Protocolo = P("Protocolo") },
            Ensaio =
            {
                DataEnsaio = P("DataEnsaio"),
                NumeroGRU = P("NumeroGRU"),
                PadraoUtilizado = P("PadraoUtilizado"),
                VelMaxEnsaio = P("VelMaxEnsaio")
            },
            Veiculo =
            {
                Placa = P("Placa"),
                Renavam = P("Renavam")
            }
        };
    }

    /// <summary>
    /// Lê o XML InformarSelagemEnvio de forma tolerante ao formato legado do SGA.
    /// </summary>
    private static InformarSelagemEnvio LerInformarSelagem(string caminho)
    {
        var doc = new XmlDocument();
        doc.Load(caminho);

        string P(string nomeLocal)
        {
            var ns = doc.GetElementsByTagName(nomeLocal);
            return ns.Count > 0 ? (ns[0]?.InnerText ?? "").Trim() : "";
        }

        return new InformarSelagemEnvio
        {
            Operacao = 3,
            Url = P("Url"),
            TipoPosto = P("TipoPosto"),
            Equipamento =
            {
                NroSerie = P("NroSerie"),
                Marca = P("Marca"),
                Modelo = P("Modelo"),
                Redutor = P("Redutor"),
                ConstK = P("ConstK"),
                TipoRegistro = P("TipoRegistro"),
                EscalaVelocidade = P("EscalaVelocidade"),
                AnoInstrumento = P("AnoInstrumento"),
                PAM = P("PAM")
            },
            Veiculo =
            {
                Placa = P("Placa"),
                Renavam = P("Renavam"),
                Chassi = P("Chassi"),
                Pneu = P("Pneu"),
                Aro = P("Aro")
            },
            Selagem =
            {
                GRUSelagem = P("GRUSelagem"),
                Velocidade = P("Velocidade"),
                SelosAdesivos = P("SelosAdesivos"),
                SelosPlasticos = P("SelosPlasticos"),
                SeloPlasticoCaixaSensor = P("SeloPlasticoCaixaSensor")
            }
        };
    }

    /// <summary>
    /// Separa uma lista de selos (ex.: "181K044803546  180H012259785") em
    /// itens { tipo, numero }. Regra confirmada pelo cliente: os 3 primeiros
    /// dígitos são o VALUE do select de tipo, e o resto é o número do selo.
    /// </summary>
    private static List<object> SepararSelos(string lista)
    {
        var resultado = new List<object>();
        if (string.IsNullOrWhiteSpace(lista)) return resultado;

        var itens = lista.Split(new[] { ' ', '\t', '\r', '\n' }, StringSplitOptions.RemoveEmptyEntries);
        foreach (var item in itens)
        {
            var t = item.Trim();
            if (t.Length <= 3) continue; // sem número após o tipo; ignora
            var tipo = t.Substring(0, 3);
            var numero = t.Substring(3);
            resultado.Add(new { tipo, numero });
        }
        return resultado;
    }

    /// <summary>
    /// O SGA às vezes envia um ano "codificado" inválido (ex.: 999). O cliente
    /// corrige na origem, mas por segurança: só repassa o ano se for um ano
    /// plausível de 4 dígitos; caso contrário manda vazio (não preenche o campo).
    /// </summary>
    private static string AnoValidoOuVazio(string ano)
    {
        var a = (ano ?? "").Trim();
        if (a.Length == 4 && int.TryParse(a, out var n) && n >= 1960 && n <= DateTime.Now.Year + 1)
            return a;
        return "";
    }

    // Limite de caracteres da mensagem de retorno (o SGA/sistema trunca/quebra
    // acima disso). Ajustável por variável de ambiente CONECT_MSG_MAX.
    private static readonly int MensagemMaxChars =
        int.TryParse(Environment.GetEnvironmentVariable("CONECT_MSG_MAX"), out var m) && m > 0 ? m : 150;

    /// <summary>
    /// Limita o tamanho da mensagem de retorno para caber no sistema que a lê.
    /// Estratégia (preserva o sentido):
    ///   1) se couber no limite, devolve como está;
    ///   2) senão, corta na PRIMEIRA frase (primeiro ponto final) — e se essa
    ///      frase couber no limite, usa ela (com o ".");
    ///   3) senão, corta no limite SEM quebrar palavra.
    /// Aplicada às mensagens que vêm do site (podem ser longas); as mensagens
    /// fixas do host já são curtas.
    /// </summary>
    private static string LimitarMensagem(string texto, int max = 0)
    {
        var s = (texto ?? "").Trim();
        if (max <= 0) max = MensagemMaxChars;
        if (s.Length <= max) return s;

        // 1) tenta a primeira frase (até o primeiro ponto final, inclusive).
        var iPonto = s.IndexOf('.');
        if (iPonto >= 0)
        {
            var frase = s.Substring(0, iPonto + 1).Trim();
            if (frase.Length <= max && frase.Length > 0)
                return frase;
        }

        // 2) corta no limite sem quebrar palavra.
        var corte = s.Substring(0, max);
        var ultimoEspaco = corte.LastIndexOf(' ');
        if (ultimoEspaco > max / 2) // só recua até o espaço se não perder quase tudo
            corte = corte.Substring(0, ultimoEspaco);
        return corte.Trim();
    }

    // ---- Operação 13: consulta de lote de placas ----------------------------

    private static void ProcessarLote(string caminho)
    {
        var envio = LerLote(caminho);
        Log.Info($"Op.13 Lote | {envio.Lote.Count} placas ({Path.GetFileName(caminho)})");

        var resposta = new ConsultaLotePlacasResposta { Status = true };
        int ok = 0, falhou = 0, n = 0;
        int total = envio.Lote.Count;

        foreach (var item in envio.Lote)
        {
            n++;
            Log.Info($"Op.13 consultando placa {n}/{total}: {item.Placa} (cliente {item.CodCliente})");

            // Avisa a extensão para mostrar o progresso (ex.: 30/120) na tela.
            EnviarProgressoLote(n, total, item.Placa);

            var r = ConsultarUmaPlaca(item.Placa, "", "");

            // Sessão do Cronotacógrafo não está logada: ABORTA o lote inteiro de
            // uma vez (em vez de tentar placa por placa à toa). Devolve STATUS
            // geral False + a mensagem clara, mais limpo para o usuário final.
            if (r.NaoLogado)
            {
                var msgErro = LimitarMensagem(r.Message);
                EnviarProgressoLote(total, total, "", concluido: true, erro: msgErro);
                resposta.Status = false;
                resposta.Consultas.Clear();
                resposta.Message = msgErro;
                Log.Info($"Op.13 ABORTADO na placa {n}/{total}: sessão não logada.");
                GravarRespostaLote(resposta, caminho);
                return;
            }

            var consulta = MontarItemLote(item, r);
            resposta.Consultas.Add(consulta);

            if (consulta.StatusConsulta) ok++; else falhou++;
        }

        // Sinaliza que o lote terminou (a extensão esconde o indicador).
        EnviarProgressoLote(total, total, "", concluido: true);

        resposta.Message = $"CONSULTA DE LOTE FINALIZADA. {ok} ok, {falhou} sem dados.";
        Log.Info($"Op.13 lote concluído: {ok} ok, {falhou} sem dados de {total}.");

        GravarRespostaLote(resposta, caminho);
    }

    /// <summary>
    /// Envia à extensão o progresso do lote para exibição na tela (overlay +
    /// badge). É só informativo; não espera resposta.
    /// </summary>
    private static void EnviarProgressoLote(int atual, int total, string placa, bool concluido = false, string erro = "")
    {
        try
        {
            NativeMessaging.WriteMessage(new
            {
                tipo = "progresso_lote",
                atual,
                total,
                placa = placa ?? "",
                concluido,
                erro = erro ?? ""
            });
        }
        catch { /* progresso é best-effort; nunca derruba o lote */ }
    }

    // ---- Trata a resposta da extensão --------------------------------------

    private static void TratarMensagemDaExtensao(JsonElement msg)
    {
        if (!msg.TryGetProperty("tipo", out var tipoEl)) return;
        var tipo = tipoEl.GetString();

        if (tipo == "pong")
        {
            Log.Info("pong recebido da extensão. Liberando a fila.");
            ExtensaoPronta.Set(); // extensão pronta -> a fila pode processar
            return;
        }

        // Keepalive: a extensão (MV3) manda isso a cada ~20s para manter o
        // service worker vivo. RESPONDEMOS com um ack — o MV3 conta a mensagem
        // RECEBIDA como atividade de porta, renovando o ciclo de vida do worker
        // de forma confiável, SEM precisar reiniciar o host.
        if (tipo == "keepalive")
        {
            try { NativeMessaging.WriteMessage(new { tipo = "keepalive_ack" }); } catch { }
            return;
        }

        // Aceita o resultado das consultas (resultado_selagem), da informação
        // de selagem (resultado_informar) e da informação de ensaio
        // (resultado_informar_ensaio) — o canal de resposta é o mesmo
        // (sinaliza a thread que está esperando).
        if (tipo != "resultado_selagem" && tipo != "resultado_informar"
            && tipo != "resultado_informar_ensaio" && tipo != "resultado_veiculo_documento") return;

        var id = msg.GetProperty("id").GetString() ?? "";
        if (!Pendentes.ContainsKey(id))
        {
            Log.Error($"Resultado recebido para id desconhecido/expirado: {id}");
            return;
        }

        var status = msg.TryGetProperty("status", out var st) && st.GetBoolean();
        var message = msg.TryGetProperty("message", out var mm) ? mm.GetString() ?? "" : "";
        var naoEncontrado = msg.TryGetProperty("naoEncontrado", out var ne) && ne.ValueKind == JsonValueKind.True;
        var naoLogado = msg.TryGetProperty("naoLogado", out var nl) && nl.ValueKind == JsonValueKind.True;

        // Quando o site respondeu "Nenhum resultado encontrado.", padronizamos a
        // Message no formato EXATO que o SGA espera (texto em maiúsculas, com o
        // "×" do botão fechar e a quebra de linha), independente de variações
        // de capitalização da página.
        if (naoEncontrado)
            message = "×\nNENHUM RESULTADO ENCONTRADO.";

        var resultado = new ResultadoConsulta { Status = status, Message = message, NaoLogado = naoLogado };
        if (status && msg.TryGetProperty("dados", out var dados) && dados.ValueKind == JsonValueKind.Object)
            resultado.Dados = dados.Clone(); // guarda o JSON bruto para quem consumir

        // Op. 3 (informar selagem) no sucesso: protocolo gerado + situação.
        if (msg.TryGetProperty("protocolo", out var pr) && pr.ValueKind == JsonValueKind.String)
            resultado.Protocolo = pr.GetString() ?? "";
        if (msg.TryGetProperty("situacao", out var si) && si.ValueKind == JsonValueKind.String)
            resultado.Situacao = si.GetString() ?? "";

        // Entrega o resultado para a thread da fila (que está esperando) e a
        // acorda. A montagem/gravação do XML é feita lá, de forma sequencial.
        lock (RespostaLock)
        {
            RespostaBrutaAtual = resultado;
            SinalResposta?.Set();
        }
    }

    private static void PreencherDados(ConsultaSelagemResposta r, JsonElement d)
    {
        if (d.TryGetProperty("veiculo", out var v))
        {
            r.Veiculo.Renavam = S(v, "renavam");
            r.Veiculo.Placa = S(v, "placa");
            r.Veiculo.Marca = S(v, "marca");
            r.Veiculo.Modelo = S(v, "modelo");
            r.Veiculo.Ano = S(v, "ano");
            r.Veiculo.Aro = S(v, "aro");
            r.Veiculo.Pneu = S(v, "pneu");
            r.Veiculo.Chassi = S(v, "chassi");
        }
        if (d.TryGetProperty("equipamento", out var e))
        {
            r.Equipamento.Marca = S(e, "marca");
            r.Equipamento.Modelo = S(e, "modelo");
            r.Equipamento.NroSerie = S(e, "nroSerie");
            r.Equipamento.ConstK = S(e, "constK");
            r.Equipamento.Redutor = S(e, "redutor");
        }
        if (d.TryGetProperty("selagem", out var s))
        {
            r.Selagem.DataSelagem = S(s, "dataSelagem");
            r.Selagem.PostoSelagem = S(s, "postoSelagem");
            r.Selagem.Protocolo = S(s, "protocolo");
            r.Selagem.SelosAdesivos = S(s, "selosAdesivos");
            r.Selagem.SelosPlasticos = S(s, "selosPlasticos");
            r.Selagem.Situacao = S(s, "situacao");
        }
        if (d.TryGetProperty("ensaio", out var en))
        {
            r.Ensaio.UFEnsaio = S(en, "ufEnsaio");
            r.Ensaio.PostoEnsaio = S(en, "postoEnsaio");
            r.Ensaio.DataEnsaio = S(en, "dataEnsaio");
            r.Ensaio.VelMax = S(en, "velMax");
            r.Ensaio.PadraoUtilizado = S(en, "padraoUtilizado");
        }
        if (d.TryGetProperty("resultado", out var re))
        {
            r.Resultado.UFResultado = S(re, "ufResultado");
            r.Resultado.RespTecnico = S(re, "respTecnico");
            r.Resultado.DataEmissao = S(re, "dataEmissao");
            r.Resultado.DataValidade = S(re, "dataValidade");
            r.Resultado.NumCertificado = S(re, "numCertificado");
            r.Resultado.TipoCertificado = S(re, "tipoCertificado");
        }
        if (d.TryGetProperty("gru", out var g))
        {
            r.GRU.NumGRU = S(g, "numGru");
            r.GRU.DataPag = S(g, "dataPag");
            r.GRU.ValorPag = S(g, "valorPag");
            r.GRU.ValorGru = S(g, "valorGru");
        }
    }

    private static string S(JsonElement obj, string prop) =>
        obj.TryGetProperty(prop, out var el) && el.ValueKind == JsonValueKind.String
            ? el.GetString() ?? ""
            : "";

    // ---- Grava o XML de resposta em C:\sga\resp -----------------------------

    private static void GravarResposta(ConsultaSelagemResposta resposta, PedidoPendente pendente)
    {
        // O SGA usa o MESMO nome de arquivo nas duas pastas (req e resp):
        //   SGA local:  C:\sga\req\ADM.XML      -> C:\sga\resp\ADM.XML
        //   SGA nuvem:  C:\sga\req\SGaCloud.xml  -> C:\sga\resp\SGaCloud.xml
        // Por isso o arquivo de resposta mantém EXATAMENTE o mesmo nome de
        // arquivo do envio (inclusive a extensão, ex.: .XML maiúsculo).
        var nomeArquivo = Path.GetFileName(pendente.ArquivoOrigem);
        var destino = Path.Combine(RespDir, nomeArquivo);

        try
        {
            Serializar(resposta, destino);
            var placaRet = resposta.Veiculo?.Placa ?? "";
            var detalhe = resposta.Status
                ? $"Placa={placaRet} Protocolo={resposta.Selagem?.Protocolo}"
                : $"Message={resposta.Message}";
            Log.Info($"Resposta gravada: {destino} (STATUS={resposta.Status} | {detalhe})");

            // Remove o arquivo de requisição já processado.
            try { File.Delete(pendente.ArquivoOrigem); } catch { /* best-effort */ }
        }
        catch (Exception ex)
        {
            Log.Error($"Falha ao gravar resposta '{destino}': {ex.Message}");
        }
        // (O EmProcessamento é liberado no finally de ProcessarEnvio.)
    }

    // ---- Serialização XML ---------------------------------------------------

    /// <summary>
    /// Lê o XML de envio do SGA de forma TOLERANTE ao formato legado.
    ///
    /// O SGA gera um XML que o XmlSerializer padrão do .NET rejeita por dois
    /// motivos:
    ///   1. O namespace é "www.canainfo.com.br" (sem http://), o que confunde
    ///      o casamento rígido de elementos.
    ///   2. Campos booleanos vêm como "True"/"False" (maiúsculo), mas o XML
    ///      padrão exige "true"/"false" minúsculo — isso quebrava na leitura
    ///      do elemento <ConsultaGRU>.
    ///
    /// Por isso lemos os campos manualmente por NOME LOCAL do elemento
    /// (ignorando o namespace) e tratamos o booleano de forma case-insensitive.
    /// </summary>
    private static ConsultaSelagemEnvio LerEnvio(string caminho)
    {
        var doc = new XmlDocument();
        doc.Load(caminho);

        string Pegar(string nomeLocal)
        {
            // Busca o elemento pelo nome local, independente do namespace.
            var nós = doc.GetElementsByTagName(nomeLocal);
            return nós.Count > 0 ? (nós[0]?.InnerText ?? "").Trim() : "";
        }

        bool PegarBool(string nomeLocal)
        {
            var v = Pegar(nomeLocal);
            return v.Equals("true", StringComparison.OrdinalIgnoreCase)
                || v.Equals("1", StringComparison.OrdinalIgnoreCase)
                || v.Equals("sim", StringComparison.OrdinalIgnoreCase);
        }

        int PegarInt(string nomeLocal)
        {
            var v = Pegar(nomeLocal);
            return int.TryParse(v, out var n) ? n : 0;
        }

        return new ConsultaSelagemEnvio
        {
            Operacao = PegarInt("Operacao"),
            Url = Pegar("Url"),
            Placa = Pegar("Placa"),
            Renavam = Pegar("Renavam"),
            Chassi = Pegar("Chassi"),
            ConsultaGRU = PegarBool("ConsultaGRU"),
            UrlConsultaGRU = Pegar("UrlConsultaGRU")
        };
    }

    /// <summary>
    /// Monta uma descrição legível dos critérios de busca para o log, mostrando
    /// apenas os campos efetivamente preenchidos (placa, renavam e/ou chassi).
    /// Assim o log deixa claro se a consulta foi por placa OU por renavam.
    /// </summary>
    private static string DescreverCriterios(ConsultaSelagemEnvio e)
    {
        var partes = new List<string>();
        if (!string.IsNullOrWhiteSpace(e.Placa)) partes.Add($"Placa={e.Placa}");
        if (!string.IsNullOrWhiteSpace(e.Renavam)) partes.Add($"Renavam={e.Renavam}");
        if (!string.IsNullOrWhiteSpace(e.Chassi)) partes.Add($"Chassi={e.Chassi}");
        return partes.Count > 0 ? string.Join(" ", partes) : "(sem criterios)";
    }

    // ---- Leitura/montagem/gravação do LOTE (Op. 13) -------------------------

    /// <summary>
    /// Lê o envio de lote (ConsultaLotePlacasEnvio) de forma tolerante ao
    /// formato legado do SGA (namespace sem http://).
    /// </summary>
    private static ConsultaLotePlacasEnvio LerLote(string caminho)
    {
        var doc = new XmlDocument();
        doc.Load(caminho);

        string Pegar(XmlNode? no, string nomeLocal)
        {
            if (no == null) return "";
            foreach (XmlNode filho in no.ChildNodes)
                if (filho.LocalName == nomeLocal)
                    return (filho.InnerText ?? "").Trim();
            return "";
        }

        var envio = new ConsultaLotePlacasEnvio
        {
            Operacao = 13
        };

        foreach (XmlNode no in doc.GetElementsByTagName("Lote"))
        {
            var id = 0;
            if (no.Attributes?["Id"]?.Value is string s) int.TryParse(s, out id);
            envio.Lote.Add(new LoteItemEnvio
            {
                Id = id,
                Placa = Pegar(no, "Placa"),
                CodCliente = Pegar(no, "CodCliente")
            });
        }

        return envio;
    }

    /// <summary>
    /// Monta um item de resposta do lote a partir do resultado cru da consulta
    /// de uma placa. Mapeia os mesmos dados da Op. 6 para o layout do lote.
    /// </summary>
    private static LoteItemResposta MontarItemLote(LoteItemEnvio item, ResultadoConsulta r)
    {
        var c = new LoteItemResposta
        {
            Id = item.Id,
            CodCliente = item.CodCliente,
            StatusConsulta = r.Status
        };
        // Placa sempre volta (mesmo sem dados, para o SGA casar pelo Id/placa).
        c.Veiculo.Placa = item.Placa;

        if (!r.Status || !r.Dados.HasValue)
            return c; // sem dados: StatusConsulta=False, campos vazios.

        var d = r.Dados.Value;

        if (d.TryGetProperty("veiculo", out var v))
        {
            c.Veiculo.Renavam = S(v, "renavam");
            c.Veiculo.Placa = S(v, "placa").Length > 0 ? S(v, "placa") : item.Placa;
            c.Veiculo.Marca = S(v, "marca");
            c.Veiculo.Modelo = S(v, "modelo");
            c.Veiculo.Ano = S(v, "ano");
            c.Veiculo.Aro = S(v, "aro");
            c.Veiculo.Pneu = S(v, "pneu");
        }
        if (d.TryGetProperty("selagem", out var s))
        {
            c.Selagem.DataSelagem = S(s, "dataSelagem");
            c.Selagem.PostoSelagem = S(s, "postoSelagem");
        }
        if (d.TryGetProperty("ensaio", out var en))
        {
            c.Ensaio.UFEnsaio = S(en, "ufEnsaio");
            c.Ensaio.PostoEnsaio = S(en, "postoEnsaio");
            c.Ensaio.DataEnsaio = S(en, "dataEnsaio");
            c.Ensaio.VelMax = S(en, "velMax");
            c.Ensaio.PadraoUtilizado = S(en, "padraoUtilizado");
        }
        if (d.TryGetProperty("equipamento", out var eq))
        {
            c.Equipamento.Marca = S(eq, "marca");
            c.Equipamento.Modelo = S(eq, "modelo");
            c.Equipamento.NroSerie = S(eq, "nroSerie");
        }
        if (d.TryGetProperty("resultado", out var re))
        {
            c.Resultado.UFResultado = S(re, "ufResultado");
            c.Resultado.RespTecnico = S(re, "respTecnico");
            c.Resultado.DataEmissao = S(re, "dataEmissao");
            c.Resultado.DataValidade = S(re, "dataValidade");
            c.Resultado.NumCertificado = S(re, "numCertificado");
            c.Resultado.TipoCertificado = S(re, "tipoCertificado");

            // Certificado1 e Certificado2 — hoje repetem a mesma informação do
            // resultado (confirmar o porquê com o responsável da Conectividade
            // atual; por ora seguimos o padrão de repetir).
            c.Certificado1.NroDocto1 = c.Resultado.NumCertificado;
            c.Certificado1.Tipo1 = c.Resultado.TipoCertificado;
            c.Certificado2.NroDocto2 = c.Resultado.NumCertificado;
            c.Certificado2.Tipo2 = c.Resultado.TipoCertificado;
        }

        return c;
    }

    private static void GravarRespostaLote(ConsultaLotePlacasResposta resposta, string caminhoOrigem)
    {
        var nomeArquivo = Path.GetFileName(caminhoOrigem);
        var destino = Path.Combine(RespDir, nomeArquivo);
        try
        {
            SerializarLote(resposta, destino);
            Log.Info($"Resposta de lote gravada: {destino} ({resposta.Consultas.Count} placas)");
            try { File.Delete(caminhoOrigem); } catch { /* best-effort */ }
        }
        catch (Exception ex)
        {
            Log.Error($"Falha ao gravar resposta de lote '{destino}': {ex.Message}");
        }
    }

    private static void SerializarLote(ConsultaLotePlacasResposta obj, string caminho)
        => SerializarXml(typeof(ConsultaLotePlacasResposta), obj!, caminho);

    private static void Serializar<T>(T obj, string caminho)
        => SerializarXml(typeof(T), obj!, caminho);

    /// <summary>
    /// Serializa um objeto em XML no formato que o SGA espera:
    ///   - namespace padrão "www.canainfo.com.br" (sem prefixo);
    ///   - campos vazios como &lt;Campo&gt;&lt;/Campo&gt; (tag aberta/fechada),
    ///     NÃO como &lt;Campo /&gt; (self-closing). O XmlWriter padrão do .NET
    ///     gera self-closing; o FullEndElementWriter força o formato completo.
    ///   - escrita atômica (.tmp + rename) para o SGA nunca ler pela metade.
    /// </summary>
    private static void SerializarXml(Type tipo, object obj, string caminho)
    {
        var ser = new XmlSerializer(tipo);
        // OmitXmlDeclaration: a DLL legada do SGA (Load_Objetos) NÃO aceita a
        // linha <?xml version="1.0" encoding="utf-8"?> no topo — com ela, o
        // Load_Objetos estourava "objeto não definido" (80004003). Confirmado
        // por diagnóstico no SGA: removendo a declaração, o Load_Objetos passa
        // (STATUS=True). O app antigo gravava o XML SEM essa primeira linha.
        var settings = new XmlWriterSettings
        {
            Indent = true,
            Encoding = new System.Text.UTF8Encoding(false),
            OmitXmlDeclaration = true
        };
        var ns = new XmlSerializerNamespaces();
        ns.Add("", "www.canainfo.com.br");

        // O arquivo temporário NÃO pode terminar em ".xml": o SGA fica em loop
        // chamando CheckFile(C:\sga\resp\<nome>.xml) e, dependendo da versão, a
        // checagem/leitura poderia pegar um ".xml.tmp" ainda em escrita e a DLL
        // Load_Objetos estourava "objeto não definido" (80004003). Usamos uma
        // extensão sem ".xml" (".writing") para o SGA jamais enxergar o rascunho.
        var tmp = caminho + ".writing";
        using (var inner = XmlWriter.Create(tmp, settings))
        using (var writer = new FullEndElementWriter(inner))
        {
            ser.Serialize(writer, obj, ns);
            writer.Flush();
            inner.Flush();
        }

        // Rename ATÔMICO: substitui o arquivo final de uma vez (overwrite:true),
        // sem o passo "Delete + Move" que deixava uma janela em que o <nome>.xml
        // NÃO existia — era nessa janela que o SGA lia e a DLL falhava.
        // O arquivo .xml só "aparece" para o SGA já completo.
        File.Move(tmp, caminho, overwrite: true);
    }

    /// <summary>
    /// XmlWriter que transforma todo WriteEndElement em WriteFullEndElement,
    /// fazendo elementos vazios saírem como &lt;Tag&gt;&lt;/Tag&gt; em vez de
    /// &lt;Tag /&gt; — formato que o SGA usa/espera.
    /// </summary>
    private sealed class FullEndElementWriter : XmlWriter
    {
        private readonly XmlWriter _w;
        public FullEndElementWriter(XmlWriter inner) => _w = inner;

        public override void WriteEndElement() => _w.WriteFullEndElement();

        // Demais membros apenas delegam para o writer interno.
        public override void WriteFullEndElement() => _w.WriteFullEndElement();
        public override void WriteStartElement(string? prefix, string localName, string? ns) => _w.WriteStartElement(prefix, localName, ns);
        public override void WriteStartDocument() => _w.WriteStartDocument();
        public override void WriteStartDocument(bool standalone) => _w.WriteStartDocument(standalone);
        public override void WriteEndDocument() => _w.WriteEndDocument();
        public override void WriteString(string? text) => _w.WriteString(text);
        public override void WriteStartAttribute(string? prefix, string localName, string? ns) => _w.WriteStartAttribute(prefix, localName, ns);
        public override void WriteEndAttribute() => _w.WriteEndAttribute();
        public override void WriteCData(string? text) => _w.WriteCData(text);
        public override void WriteComment(string? text) => _w.WriteComment(text);
        public override void WriteProcessingInstruction(string name, string? text) => _w.WriteProcessingInstruction(name, text);
        public override void WriteEntityRef(string name) => _w.WriteEntityRef(name);
        public override void WriteCharEntity(char ch) => _w.WriteCharEntity(ch);
        public override void WriteWhitespace(string? ws) => _w.WriteWhitespace(ws);
        public override void WriteChars(char[] buffer, int index, int count) => _w.WriteChars(buffer, index, count);
        public override void WriteRaw(char[] buffer, int index, int count) => _w.WriteRaw(buffer, index, count);
        public override void WriteRaw(string data) => _w.WriteRaw(data);
        public override void WriteSurrogateCharEntity(char lowChar, char highChar) => _w.WriteSurrogateCharEntity(lowChar, highChar);
        public override void WriteBase64(byte[] buffer, int index, int count) => _w.WriteBase64(buffer, index, count);
        public override void WriteDocType(string name, string? pubid, string? sysid, string? subset) => _w.WriteDocType(name, pubid, sysid, subset);
        public override string? LookupPrefix(string ns) => _w.LookupPrefix(ns);
        public override WriteState WriteState => _w.WriteState;
        public override void Flush() => _w.Flush();
        public override void Close() => _w.Close();
    }

    private static void EsperarArquivoLiberar(string caminho, int tentativas = 20)
    {
        for (int i = 0; i < tentativas; i++)
        {
            try
            {
                using var fs = File.Open(caminho, FileMode.Open, FileAccess.Read, FileShare.None);
                return; // conseguiu abrir exclusivo => liberado
            }
            catch (IOException)
            {
                Thread.Sleep(100);
            }
        }
    }

    private sealed class PedidoPendente
    {
        public string ArquivoOrigem { get; set; } = "";
        public string Placa { get; set; } = "";
    }

    /// <summary>
    /// Resultado cru de UMA consulta à extensão: status, mensagem e o bloco
    /// de dados em JSON (quando houve sucesso). Reaproveitado por Op. 6 e 13.
    /// </summary>
    private sealed class ResultadoConsulta
    {
        public bool Status { get; set; }
        // Op. 3 (informar selagem) no sucesso: protocolo gerado e situação.
        public string Protocolo { get; set; } = "";
        public string Situacao { get; set; } = "";
        public string Message { get; set; } = "";
        public JsonElement? Dados { get; set; }
        // true quando a extensão informou que a sessão do Cronotacógrafo não
        // está logada — usado para ABORTAR o lote de uma vez (em vez de tentar
        // placa por placa).
        public bool NaoLogado { get; set; }
    }
}
