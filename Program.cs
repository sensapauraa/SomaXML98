using System.Diagnostics;
using System.Drawing.Drawing2D;
using System.Globalization;
using System.IO;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Text;
using System.Text.Json;
using System.Xml.Linq;

namespace SomaXml98;

static class Program
{
    [STAThread]
    static void Main()
    {
        // De propósito, sem Application.EnableVisualStyles(): assim os controles do sistema
        // (botões, barras de rolagem, caixas) ficam com o visual clássico, estilo Windows 98.
        Application.SetHighDpiMode(HighDpiMode.SystemAware);
        Application.SetCompatibleTextRenderingDefault(false);
        Application.Run(new MainForm());
    }
}

// ---------------------------------------------------------------------
// Informações do programa
// ---------------------------------------------------------------------

static class Info
{
    public const string Nome = "Soma XMLs";
    public const string Versao = "2.2.3";
    public const string Credito = "Idealizado por João Vitor Zago e desenvolvido via Claude IA.";
    public const string Instagram = "http://instagram.com/sensapaura";
    public const string Spotify = "https://open.spotify.com/user/12152458508?si=YsHeYGSOR6SDpZizuqS_5w&utm_source=copy-link";

    public static readonly string Historico = string.Join("\r\n", new[]
    {
        "Versão 2.2.3",
        "  Corrigido",
        "    - A coluna Pasta / nota crescia um pouco a cada vez que uma pasta era marcada ou desmarcada; as larguras agora só são guardadas quando o usuário redimensiona uma coluna.",
        "",
        "Versão 2.2.2",
        "  Corrigido",
        "    - A largura das colunas redimensionadas voltava ao padrão ao remontar a tabela; as larguras agora são fixadas em pixels e salvas.",
        "    - Linha-guia vertical exibida novamente ao arrastar a borda de uma coluna.",
        "",
        "Versão 2.2.1",
        "  Corrigido",
        "    - A largura das colunas voltava ao padrão ao marcar a caixa de uma pasta; agora é mantida e salva entre sessões.",
        "    - A primeira pasta ficava selecionada (em azul) sem o usuário pedir ao clicar nas caixas e botões da tabela.",
        "",
        "Versão 2.2.0",
        "  Adicionado",
        "    - Botão de mover a pasta (seta) ao lado da caixa de conclusão, que também devolve a pasta ao local de origem.",
        "    - Opção de exibir a lista de pastas e arquivos em 1, 2 ou 3 colunas (Opções > Aparência).",
        "    - Dicas ao passar o mouse sobre a caixa e o botão de cada pasta.",
        "  Alterado",
        "    - Marcar a pasta como concluída passou a apenas riscá-la e acinzentá-la; mover a pasta é uma ação separada.",
        "    - Em Opções > Comportamento, a pasta de destino é usada pelo botão de mover, sem caixa de ativação.",
        "",
        "Versão 2.1.3",
        "  Alterado",
        "    - Redes sociais da janela Sobre exibidas lado a lado, com ícone de 16 px e o nome de cada rede.",
        "",
        "Versão 2.1.2",
        "  Alterado",
        "    - Abas da janela de Opções no relevo clássico do Windows 98, com fundo cinza.",
        "    - Indicador de redimensionamento da barra de status passou a ser apenas visual.",
        "  Corrigido",
        "    - Desenho do indicador de redimensionamento da barra de status.",
        "",
        "Versão 2.1.1",
        "  Alterado",
        "    - Abas da janela de Opções redesenhadas em tons de cinza, sem as bordas brancas do controle do sistema.",
        "",
        "Versão 2.1.0",
        "  Adicionado",
        "    - Reordenação das colunas, arrastando o título na tabela ou pelas Opções, com a ordem salva.",
        "    - Ordenação por coluna ao clicar no título (pastas e notas), com indicador de direção.",
        "    - Marcação de pasta como concluída (texto riscado e acinzentado), preservada entre sessões.",
        "    - Opção para mover a pasta concluída para uma pasta de destino, com retorno ao local de origem ao desmarcar.",
        "    - Filtro por emitente (CNPJ, xNome ou xFant): notas de outros emitentes iniciam desmarcadas.",
        "    - Inclusão de arquivos XML avulsos, por botão ou arrastando para a lista.",
        "    - Divisor redimensionável entre a lista de pastas e os resultados, com a altura salva.",
        "    - Sugestão de coluna Nome fantasia do emitente.",
        "",
        "Versão 2.0.0",
        "  Adicionado",
        "    - Janela de Opções (colunas visíveis, aparência e comportamento) com preferências salvas entre sessões.",
        "    - Colunas Cliente destino e Cidade destino, extraídas do grupo dest do XML.",
        "    - Colunas extras configuráveis por tag ou caminho do XML, com catálogo de 21 sugestões.",
        "    - Janela Sobre com versão, créditos e links.",
        "  Alterado",
        "    - Botões da barra de título desenhados em código, corrigindo glifos exibidos incorretamente.",
        "  Removido",
        "    - Botão Expandir tudo.",
        "",
        "Versão 1.6.0",
        "  Adicionado",
        "    - Interface no estilo Windows 98: barra de título própria, controles em relevo, ícones de 16 px, árvore [+]/[-] e barra de status.",
        "    - Ícone do aplicativo (16, 32 e 256 px).",
        "",
        "Versão 1.5.0",
        "  Adicionado",
        "    - Tema escuro com cantos arredondados e layout compacto.",
        "    - Lista de pastas com ícones, remoção individual e destaque da área de soltar durante o arraste.",
        "",
        "Versão 1.4.0",
        "  Adicionado",
        "    - Seleção individual das notas que compõem a soma, com recálculo imediato dos totais.",
        "    - Notas de valor zero iniciam desmarcadas.",
        "  Removido",
        "    - Coluna Série.",
        "",
        "Versão 1.3.0",
        "  Alterado",
        "    - Resultados unificados em uma lista hierárquica por pasta, retraída por padrão e com linhas alternadas.",
        "",
        "Versão 1.2.0",
        "  Adicionado",
        "    - Seleção de várias pastas por operação e suporte a arrastar e soltar a partir do Explorador.",
        "    - Total geral sem duplicidade de notas entre pastas aninhadas.",
        "",
        "Versão 1.1.0",
        "  Adicionado",
        "    - Totais separados por pasta.",
        "  Alterado",
        "    - Seletor de pastas substituído pelo diálogo nativo do Explorador.",
        "",
        "Versão 1.0.0",
        "  Versão inicial: leitura de NF-e em XML e soma dos valores de pagamento (vPag), reconstruída a partir do executável original."
    });
}

// ---------------------------------------------------------------------
// Modelo
// ---------------------------------------------------------------------

class NotaXml
{
    public string Arquivo { get; set; } = "";       // muda se a pasta for movida
    public string Numero { get; init; } = "";
    public DateTime? Data { get; init; }
    public string EmissaoTexto { get; init; } = "";
    public string Cliente { get; init; } = "";
    public string Cidade { get; init; } = "";
    public string EmitCnpj { get; init; } = "";
    public string EmitNome { get; init; } = "";
    public string EmitFantasia { get; init; } = "";
    public Dictionary<string, string> Extras { get; init; } = new();
    public List<decimal> Valores { get; init; } = new();
    public bool Marcada { get; set; } = true;       // entra na soma?
    public decimal Total => Valores.Sum();          // soma dos pagamentos da nota
}

class PastaResultado
{
    public string Pasta { get; set; } = "";         // muda se a pasta for movida
    public bool Avulsos { get; init; }              // grupo dos XMLs adicionados um a um
    public bool Existe { get; init; }
    public List<NotaXml> Notas { get; } = new();
}

// Um grupo (pasta) da lista de resultados, que pode ser recolhido
class GrupoDetalhe
{
    public string Nome { get; init; } = "";
    public string Pasta { get; set; } = "";         // muda se a pasta for movida
    public bool Avulsos { get; init; }
    public bool Existe { get; init; } = true;
    public bool Aberto { get; set; } = true;
    public bool Concluida { get; set; }
    public bool Movida { get; init; }               // a pasta foi movida pelo botão (pode ser devolvida)
    public bool PodeMover => !Avulsos && Existe;
    public DataGridViewRow? Cabecalho { get; set; }
    public List<DataGridViewRow> Linhas { get; } = new();
}

// Coluna extra: uma informação do XML (tag ou caminho) mostrada como coluna
class ColunaXml
{
    public string Id { get; set; } = "";
    public string Titulo { get; set; } = "";
    public string Caminho { get; set; } = "";   // ex.: "vFrete", "dest/CNPJ", "infNFe/@Id"
    public bool Numerica { get; set; }
    public bool Visivel { get; set; } = true;
}

// Configurações do programa (os valores padrão são o estado original do software)
class Config
{
    // Colunas
    public bool ColNotas { get; set; } = true;
    public bool ColEmissao { get; set; } = true;
    public bool ColCliente { get; set; } = true;
    public bool ColCidade { get; set; } = true;
    public bool ColValor { get; set; } = true;
    public List<ColunaXml> Extras { get; set; } = new();
    public List<string> OrdemColunas { get; set; } = new();   // vazio = ordem padrão

    // Aparência
    public string EsquemaTitulo { get; set; } = "Clássico (azul)";
    public float TamanhoFonte { get; set; } = 8.25f;
    public int AlturaLinha { get; set; } = 20;
    public bool LinhasAlternadas { get; set; } = true;
    public bool PastasEmNegrito { get; set; } = true;
    public bool MostrarBarraStatus { get; set; } = true;
    public int AlturaPastas { get; set; } = 146;              // altura da área das pastas (divisor)
    public int ColunasPastas { get; set; } = 1;               // lista de pastas e arquivos em 1, 2 ou 3 colunas
    public Dictionary<string, float> LarguraColunas { get; set; } = new(); // largura em pixels de cada coluna que o usuário ajustou (vazio = padrão)

    // Comportamento
    public bool ZeradasDesmarcadas { get; set; } = true;
    public bool PastasRecolhidas { get; set; } = true;
    public bool IncluirSubpastas { get; set; } = true;
    public string FormatoData { get; set; } = "dd/MM/yyyy";
    public bool FiltrarEmissor { get; set; }
    public string EmissorFiltro { get; set; } = "";
    public string PastaDestinoConcluidas { get; set; } = "";

    // Pastas marcadas como concluídas (caminhos)
    public List<string> PastasConcluidas { get; set; } = new();

    // Pastas que foram movidas pelo botão de mover: caminho atual -> caminho de origem
    public Dictionary<string, string> PastasMovidas { get; set; } = new();

    // Formato antigo (versões até 2.1.x): caminho -> origem. É convertido ao carregar.
    public Dictionary<string, string> Concluidas { get; set; } = new();

    static string Arquivo => Path.Combine(
        Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData), "SomaXml98", "config.json");

    static readonly JsonSerializerOptions Opcoes = new() { WriteIndented = true };

    public static Config Carregar()
    {
        try
        {
            if (File.Exists(Arquivo))
            {
                var lida = JsonSerializer.Deserialize<Config>(File.ReadAllText(Arquivo)) ?? new Config();
                lida.MigrarFormatoAntigo();
                return lida;
            }
        }
        catch { /* arquivo corrompido: volta ao padrão */ }
        return new Config();
    }

    public void Salvar()
    {
        try
        {
            Directory.CreateDirectory(Path.GetDirectoryName(Arquivo)!);
            File.WriteAllText(Arquivo, JsonSerializer.Serialize(this, Opcoes));
        }
        catch { /* sem permissão para gravar: o programa continua funcionando */ }
    }

    public Config Clonar() =>
        JsonSerializer.Deserialize<Config>(JsonSerializer.Serialize(this)) ?? new Config();

    // ----- colunas: ordem, visibilidade e rótulos -----

    // Todas as colunas (menos "Pasta / nota", que é sempre a primeira), na ordem escolhida
    public List<string> IdsEmOrdem()
    {
        var padrao = new List<string> { "notas", "emissao", "cliente", "cidade" };
        padrao.AddRange(Extras.Select(e => "x:" + e.Id));
        padrao.Add("total");

        var ordem = OrdemColunas.Where(id => padrao.Contains(id)).Distinct().ToList();
        ordem.AddRange(padrao.Where(id => !ordem.Contains(id)));
        return ordem;
    }

    public bool EstaVisivel(string id)
    {
        switch (id)
        {
            case "notas": return ColNotas;
            case "emissao": return ColEmissao;
            case "cliente": return ColCliente;
            case "cidade": return ColCidade;
            case "total": return ColValor;
            default: return Extras.FirstOrDefault(e => "x:" + e.Id == id)?.Visivel ?? false;
        }
    }

    public void DefinirVisivel(string id, bool visivel)
    {
        switch (id)
        {
            case "notas": ColNotas = visivel; break;
            case "emissao": ColEmissao = visivel; break;
            case "cliente": ColCliente = visivel; break;
            case "cidade": ColCidade = visivel; break;
            case "total": ColValor = visivel; break;
            default:
                var extra = Extras.FirstOrDefault(e => "x:" + e.Id == id);
                if (extra != null)
                    extra.Visivel = visivel;
                break;
        }
    }

    public string RotuloColuna(string id)
    {
        switch (id)
        {
            case "notas": return "Notas (quantidade por pasta)";
            case "emissao": return "Emissão";
            case "cliente": return "Cliente destino";
            case "cidade": return "Cidade destino";
            case "total": return "Valor (R$)";
            default:
                var extra = Extras.FirstOrDefault(e => "x:" + e.Id == id);
                return extra == null ? id : extra.Titulo + "     [" + extra.Caminho + "]";
        }
    }

    // ----- pastas concluídas e pastas movidas -----

    static bool Igual(string a, string b) => string.Equals(a, b, StringComparison.OrdinalIgnoreCase);

    void MigrarFormatoAntigo()
    {
        foreach (var par in Concluidas)
        {
            DefinirConcluida(par.Key, true);
            if (par.Value.Length > 0)
                MarcarMovida(par.Key, par.Value);
        }
        Concluidas.Clear();
    }

    public bool EstaConcluida(string pasta) => PastasConcluidas.Any(p => Igual(p, pasta));

    public void DefinirConcluida(string pasta, bool concluida)
    {
        PastasConcluidas.RemoveAll(p => Igual(p, pasta));
        if (concluida)
            PastasConcluidas.Add(pasta);
    }

    // Caminho de onde a pasta saiu ("" se ela não foi movida pelo botão)
    public string OrigemMovida(string pasta)
    {
        var chave = PastasMovidas.Keys.FirstOrDefault(k => Igual(k, pasta));
        return chave == null ? "" : PastasMovidas[chave];
    }

    public void MarcarMovida(string atual, string origem)
    {
        RemoverMovida(atual);
        PastasMovidas[atual] = origem;
    }

    public void RemoverMovida(string atual)
    {
        var chave = PastasMovidas.Keys.FirstOrDefault(k => Igual(k, atual));
        if (chave != null)
            PastasMovidas.Remove(chave);
    }

    // A pasta mudou de lugar: o estado dela (concluída / movida) acompanha o novo caminho
    public void RenomearCaminho(string antigo, string novo)
    {
        bool concluida = EstaConcluida(antigo);
        var origem = OrigemMovida(antigo);
        DefinirConcluida(antigo, false);
        RemoverMovida(antigo);
        if (concluida)
            DefinirConcluida(novo, true);
        if (origem.Length > 0)
            MarcarMovida(novo, origem);
    }
}

// Sugestões prontas de tags do XML da NF-e
static class Sugestoes
{
    static ColunaXml Nova(string id, string titulo, string caminho, bool numerica = false) =>
        new() { Id = id, Titulo = titulo, Caminho = caminho, Numerica = numerica };

    public static readonly List<ColunaXml> Todas = new()
    {
        Nova("cnpj_dest", "CNPJ destino", "dest/CNPJ"),
        Nova("cpf_dest", "CPF destino", "dest/CPF"),
        Nova("uf_dest", "UF destino", "dest/enderDest/UF"),
        Nova("end_dest", "Endereço destino", "dest/enderDest/xLgr"),
        Nova("bairro_dest", "Bairro destino", "dest/enderDest/xBairro"),
        Nova("fone_dest", "Telefone destino", "dest/enderDest/fone"),
        Nova("emitente", "Emitente", "emit/xNome"),
        Nova("fantasia_emit", "Nome fantasia emitente", "emit/xFant"),
        Nova("cnpj_emit", "CNPJ emitente", "emit/CNPJ"),
        Nova("natop", "Natureza da operação", "natOp"),
        Nova("modelo", "Modelo", "mod"),
        Nova("serie", "Série", "serie"),
        Nova("vnf", "Valor total da nota (vNF)", "vNF", true),
        Nova("vprod", "Valor dos produtos (vProd)", "ICMSTot/vProd", true),
        Nova("vfrete", "Frete (vFrete)", "ICMSTot/vFrete", true),
        Nova("vdesc", "Desconto (vDesc)", "ICMSTot/vDesc", true),
        Nova("transp", "Transportadora", "transporta/xNome"),
        Nova("placa", "Placa do veículo", "veicTransp/placa"),
        Nova("pesob", "Peso bruto (kg)", "vol/pesoB", true),
        Nova("qvol", "Volumes", "vol/qVol", true),
        Nova("chave", "Chave de acesso", "infNFe/@Id"),
        Nova("infcpl", "Informações complementares", "infCpl")
    };
}

// Filtro por emitente da nota (tag <emit>: CNPJ, xNome ou xFant)
static class FiltroEmissor
{
    static string Normalizar(string texto)
    {
        var decomposto = texto.Normalize(NormalizationForm.FormD);
        var sb = new StringBuilder();
        foreach (var ch in decomposto)
            if (CharUnicodeInfo.GetUnicodeCategory(ch) != UnicodeCategory.NonSpacingMark)
                sb.Append(char.ToLowerInvariant(ch));
        return sb.ToString().Trim();
    }

    static string Digitos(string texto) => new(texto.Where(char.IsDigit).ToArray());

    // "filtro": um ou mais termos separados por ponto e vírgula (nome, fantasia ou CNPJ)
    public static bool Confere(string filtro, string cnpj, string nome, string fantasia)
    {
        var termos = filtro.Split(';', StringSplitOptions.RemoveEmptyEntries | StringSplitOptions.TrimEntries);
        if (termos.Length == 0)
            return true; // campo vazio: não filtra nada

        var nomeN = Normalizar(nome);
        var fantasiaN = Normalizar(fantasia);
        var cnpjD = Digitos(cnpj);

        foreach (var termo in termos)
        {
            bool numerico = termo.All(ch => char.IsDigit(ch) || ch is '.' or '-' or '/' or ' ');
            if (numerico)
            {
                var d = Digitos(termo);
                if (d.Length >= 4 && cnpjD.Contains(d))
                    return true;
                continue;
            }

            var t = Normalizar(termo);
            if (t.Length > 0 && (nomeN.Contains(t) || fantasiaN.Contains(t)))
                return true;
        }
        return false;
    }
}

// Leitura de informações do XML por "caminho" (ex.: dest/enderDest/xMun)
static class LeitorXml
{
    public static string LerCaminho(XDocument doc, string caminho)
    {
        var partes = caminho.Split('/', StringSplitOptions.RemoveEmptyEntries | StringSplitOptions.TrimEntries);
        if (partes.Length == 0)
            return "";

        XElement? atual = doc.Descendants().FirstOrDefault(x => x.Name.LocalName == partes[0]);
        for (int i = 1; i < partes.Length && atual != null; i++)
        {
            var parte = partes[i];
            if (parte.StartsWith('@'))
                return atual.Attributes().FirstOrDefault(a => a.Name.LocalName == parte[1..])?.Value.Trim() ?? "";
            atual = atual.Elements().FirstOrDefault(x => x.Name.LocalName == parte);
        }
        return atual == null || atual.HasElements ? "" : atual.Value.Trim();
    }
}

// ---------------------------------------------------------------------
// Cores e fontes clássicas
// ---------------------------------------------------------------------

static class Cl
{
    public static readonly Color Face = Color.FromArgb(192, 192, 192);
    public static readonly Color Claro = Color.FromArgb(223, 223, 223);
    public static readonly Color Sombra = Color.FromArgb(128, 128, 128);
    public static readonly Color Dica = Color.FromArgb(255, 255, 225);
    public static readonly Color Desabilitado = Color.FromArgb(128, 128, 128);
    public static readonly Color Verde = Color.FromArgb(0, 100, 0);
    public static readonly Color FaixaA = Color.FromArgb(238, 238, 238);
    public static readonly Color FaixaB = Color.FromArgb(214, 214, 214);
    public static readonly Color TituloInativo1 = Color.FromArgb(128, 128, 128);
    public static readonly Color TituloInativo2 = Color.FromArgb(192, 192, 192);

    // Mudam conforme o esquema de cores escolhido nas Opções
    public static Color Titulo1 = Color.FromArgb(0, 0, 128);
    public static Color Titulo2 = Color.FromArgb(16, 132, 208);
    public static Color Selecao = Color.FromArgb(0, 0, 128);

    public static readonly (string Nome, Color A, Color B, Color Sel)[] Esquemas =
    {
        ("Clássico (azul)", Color.FromArgb(0, 0, 128), Color.FromArgb(16, 132, 208), Color.FromArgb(0, 0, 128)),
        ("Marinho", Color.FromArgb(0, 0, 64), Color.FromArgb(0, 64, 160), Color.FromArgb(0, 0, 96)),
        ("Verde-azulado", Color.FromArgb(0, 80, 80), Color.FromArgb(0, 160, 160), Color.FromArgb(0, 96, 96)),
        ("Bordô", Color.FromArgb(112, 0, 0), Color.FromArgb(208, 72, 72), Color.FromArgb(128, 0, 0)),
        ("Roxo", Color.FromArgb(64, 0, 112), Color.FromArgb(160, 96, 208), Color.FromArgb(80, 0, 128)),
        ("Cinza", Color.FromArgb(64, 64, 64), Color.FromArgb(160, 160, 160), Color.FromArgb(64, 64, 64))
    };

    public static void AplicarEsquema(string nome)
    {
        var e = Esquemas.FirstOrDefault(x => x.Nome == nome);
        if (e.Nome == null)
            e = Esquemas[0];
        Titulo1 = e.A;
        Titulo2 = e.B;
        Selecao = e.Sel;
    }

    public static Font Fonte = new("Microsoft Sans Serif", 8.25f);
    public static Font FonteNegrito = new("Microsoft Sans Serif", 8.25f, FontStyle.Bold);
    public static Font FonteRiscada = new("Microsoft Sans Serif", 8.25f, FontStyle.Strikeout);
    public static Font FonteNegritoRiscada = new("Microsoft Sans Serif", 8.25f, FontStyle.Bold | FontStyle.Strikeout);

    public static void DefinirFonte(float tamanho)
    {
        Fonte = new Font("Microsoft Sans Serif", tamanho);
        FonteNegrito = new Font("Microsoft Sans Serif", tamanho, FontStyle.Bold);
        FonteRiscada = new Font("Microsoft Sans Serif", tamanho, FontStyle.Strikeout);
        FonteNegritoRiscada = new Font("Microsoft Sans Serif", tamanho, FontStyle.Bold | FontStyle.Strikeout);
    }
}

// Bordas em relevo, como nas janelas e botões antigos
static class Bevel
{
    public static void Elevado(Graphics g, Rectangle r)
    {
        int x0 = r.X, y0 = r.Y, x1 = r.Right - 1, y1 = r.Bottom - 1;
        using var branco = new Pen(Color.White);
        using var claro = new Pen(Cl.Claro);
        using var sombra = new Pen(Cl.Sombra);
        using var preto = new Pen(Color.Black);

        // contorno externo
        g.DrawLine(branco, x0, y0, x1 - 1, y0);
        g.DrawLine(branco, x0, y0, x0, y1 - 1);
        g.DrawLine(preto, x0, y1, x1, y1);
        g.DrawLine(preto, x1, y0, x1, y1);
        // contorno interno
        g.DrawLine(claro, x0 + 1, y0 + 1, x1 - 2, y0 + 1);
        g.DrawLine(claro, x0 + 1, y0 + 1, x0 + 1, y1 - 2);
        g.DrawLine(sombra, x0 + 1, y1 - 1, x1 - 1, y1 - 1);
        g.DrawLine(sombra, x1 - 1, y0 + 1, x1 - 1, y1 - 1);
    }

    // Botão apertado: moldura cinza escura de 1 pixel
    public static void Pressionado(Graphics g, Rectangle r)
    {
        using var sombra = new Pen(Cl.Sombra);
        g.DrawRectangle(sombra, r.X, r.Y, r.Width - 1, r.Height - 1);
    }
}

// ---------------------------------------------------------------------
// Ícones de 16x16 pixels, desenhados "no braço"
// ---------------------------------------------------------------------

static class Icones
{
    static readonly Dictionary<char, Color> Paleta = new()
    {
        ['k'] = Color.FromArgb(0, 0, 0),
        ['g'] = Color.FromArgb(128, 128, 128),
        ['l'] = Color.FromArgb(192, 192, 192),
        ['w'] = Color.FromArgb(255, 255, 255),
        ['y'] = Color.FromArgb(255, 255, 0),
        ['Y'] = Color.FromArgb(255, 255, 160),
        ['o'] = Color.FromArgb(128, 128, 0),
        ['b'] = Color.FromArgb(0, 0, 255),
        ['n'] = Color.FromArgb(0, 0, 128),
        ['r'] = Color.FromArgb(255, 0, 0),
        ['G'] = Color.FromArgb(0, 128, 0),
        ['p'] = Color.FromArgb(0, 255, 0),
        ['a'] = Color.FromArgb(255, 140, 0),
        ['m'] = Color.FromArgb(224, 0, 128),
        ['v'] = Color.FromArgb(112, 0, 176),
        ['q'] = Color.FromArgb(0, 200, 64)
    };

    static Bitmap Criar(string[] linhas)
    {
        int n = linhas.Length; // 16 ou 32 pixels
        var bmp = new Bitmap(n, n);
        for (int y = 0; y < n; y++)
            for (int x = 0; x < n; x++)
            {
                char ch = linhas[y][x];
                if (ch != '.')
                    bmp.SetPixel(x, y, Paleta[ch]);
            }
        return bmp;
    }

    // Desenha o ícone sem suavização (pixels nítidos)
    public static void Desenhar(Graphics g, Bitmap b, int x, int y)
    {
        var interpolacao = g.InterpolationMode;
        var deslocamento = g.PixelOffsetMode;
        g.InterpolationMode = InterpolationMode.NearestNeighbor;
        g.PixelOffsetMode = PixelOffsetMode.Half;
        g.DrawImage(b, new Rectangle(x, y, 16, 16), 0, 0, 16, 16, GraphicsUnit.Pixel);
        g.InterpolationMode = interpolacao;
        g.PixelOffsetMode = deslocamento;
    }

    // Ícone ampliado sem borrar (para a tela Sobre)
    public static Bitmap Ampliar(Bitmap origem, int fator)
    {
        var grande = new Bitmap(16 * fator, 16 * fator);
        using var g = Graphics.FromImage(grande);
        g.InterpolationMode = InterpolationMode.NearestNeighbor;
        g.PixelOffsetMode = PixelOffsetMode.Half;
        g.DrawImage(origem, new Rectangle(0, 0, 16 * fator, 16 * fator), 0, 0, 16, 16, GraphicsUnit.Pixel);
        return grande;
    }

    // Ícone de reserva da janela (caso o do .exe não seja encontrado)
    public static Icon CriarIcone(Bitmap origem)
    {
        using var grande = Ampliar(origem, 2);
        return Icon.FromHandle(grande.GetHicon());
    }

    public static readonly Bitmap Pasta = Criar(new[]
    {
        "................",
        "................",
        "................",
        ".oooooo.........",
        ".oyyyyo.........",
        ".oooooooooooooo.",
        ".oYYYYYYYYYYYYo.",
        ".oYyyyyyyyyyyyo.",
        ".oYyyyyyyyyyyyo.",
        ".oYyyyyyyyyyyyo.",
        ".oYyyyyyyyyyyyo.",
        ".oYyyyyyyyyyyyo.",
        ".oYyyyyyyyyyyyo.",
        ".oooooooooooooo.",
        "................",
        "................"
    });

    public static readonly Bitmap PastaMais = Criar(new[]
    {
        "................",
        "................",
        "................",
        ".oooooo.........",
        ".oyyyyo.........",
        ".oooooooooooooo.",
        ".oYYYYYYYYYYYYo.",
        ".oYyyyyyyyyyyyo.",
        ".oYyyyyyyywwwwo.",
        ".oYyyyyyyywGGwo.",
        ".oYyyyyyywwGGwww",
        ".oYyyyyyywGGGGGw",
        ".oYyyyyyywGGGGGw",
        ".oooooooowwGGwww",
        "..........wGGw..",
        "..........wwww.."
    });

    public static readonly Bitmap Documento = Criar(new[]
    {
        "................",
        "...kkkkkkkk.....",
        "...kwwwwwwkl....",
        "...kwwwwwwkkk...",
        "...kwwwwwwwwk...",
        "...kwwwwwwwwk...",
        "...kwnnnnnnwk...",
        "...kwwwwwwwwk...",
        "...kwnnnnnnwk...",
        "...kwwwwwwwwk...",
        "...kwnnnnnnwk...",
        "...kwwwwwwwwk...",
        "...kwnnnnnnwk...",
        "...kwwwwwwwwk...",
        "...kkkkkkkkkk...",
        "................"
    });

    public static readonly Bitmap Calculadora = Criar(new[]
    {
        "................",
        "..kkkkkkkkkkkk..",
        "..kllllllllllk..",
        "..klkkkkkkkklk..",
        "..klkGGGpppklk..",
        "..klkkkkkkkklk..",
        "..kllllllllllk..",
        "..klwwlwwlwwlk..",
        "..klwwlwwlwwlk..",
        "..kllllllllllk..",
        "..klwwlwwlrrlk..",
        "..klwwlwwlrrlk..",
        "..kllllllllllk..",
        "..klgglggllllk..",
        "..kkkkkkkkkkkk..",
        "................"
    });

    public static readonly Bitmap Lixeira = Criar(new[]
    {
        "................",
        "......kkkk......",
        "...kggggggggk...",
        "...kkkkkkkkkk...",
        "....kllllllk....",
        "....klglglgk....",
        "....klglglgk....",
        "....klglglgk....",
        "....klglglgk....",
        "....klglglgk....",
        "....klglglgk....",
        "....klglglgk....",
        "....klglglgk....",
        "....kllllllk....",
        "....kkkkkkkk....",
        "................"
    });

    public static readonly Bitmap XVermelho = Criar(new[]
    {
        "................",
        "................",
        "..rr........rr..",
        "...rr......rr...",
        "....rr....rr....",
        ".....rr..rr.....",
        "......rrrr......",
        ".......rr.......",
        ".......rr.......",
        "......rrrr......",
        ".....rr..rr.....",
        "....rr....rr....",
        "...rr......rr...",
        "..rr........rr..",
        "................",
        "................"
    });

    public static readonly Bitmap Informacao = Criar(new[]
    {
        "................",
        "....nnnnnnnn....",
        "...nnbbbbbbnn...",
        "..nnbbbwwbbbnn..",
        ".nnbbbbwwbbbbnn.",
        ".nbbbbbbbbbbbbn.",
        ".nbbbbwwwbbbbbn.",
        ".nbbbbbwwbbbbbn.",
        ".nbbbbbwwbbbbbn.",
        ".nbbbbbwwbbbbbn.",
        ".nbbbbbwwbbbbbn.",
        ".nnbbbwwwwbbbnn.",
        "..nnbbbbbbbbnn..",
        "...nnbbbbbbnn...",
        "....nnnnnnnn....",
        "................"
    });

    public static readonly Bitmap Engrenagem = Criar(new[]
    {
        "................",
        ".......kk.......",
        "...k...kk...k...",
        "..kwkkkwwkkklk..",
        "...kwwwwllllk...",
        "...kwwkkkkllk...",
        "...kwk....klk...",
        ".kkwwk....klgkk.",
        ".kkwlk....kggkk.",
        "...klk....kgk...",
        "...kllkkkkggk...",
        "...kllllggggk...",
        "..klkkkggkkkgk..",
        "...k...kk...k...",
        ".......kk.......",
        "................"
    });

    public static readonly Bitmap Instagram = Criar(new[]
    {
        "...kkkkkkkkkk...",
        ".kkmvvvvvvvvvkk.",
        ".kmmmmmmvvvvvvk.",
        "kmmmmmmmmmmwwvvk",
        "kmmmmmmmmmmwwmmk",
        "krrrmmwwwwmmmmmk",
        "krrrrwwwwwwmmmmk",
        "krrrwwrrrrwwmmmk",
        "krrrwwrrrrwwrrrk",
        "kaaawwrrrrwwrrrk",
        "kaaaawwwwwwrrrrk",
        "kaaaaawwwwaaarrk",
        "kyaaaaaaaaaaaaak",
        ".kyyyyaaaaaaaak.",
        ".kkyyyyyyyaaakk.",
        "...kkkkkkkkkk..."
    });

    public static readonly Bitmap Spotify = Criar(new[]
    {
        "................",
        "....kkkkkkkk....",
        "..kkqqqqqqqqkk..",
        ".kqqqqqqqqqqqqk.",
        ".kqqqqqqqqqqqqk.",
        "kqqqkkkkkkkkqqqk",
        "kqqkqqqqqqqqkqqk",
        "kqqqqqqqqqqqqqqk",
        "kqqqqkkkkkkqqqqk",
        "kqqqkqqqqqqkqqqk",
        "kqqqqqqqqqqqqqqk",
        ".kqqqqkkkkqqqqk.",
        ".kqqqkqqqqkqqqk.",
        "..kkqqqqqqqqkk..",
        "....kkkkkkkk....",
        "................"
    });

}

// ---------------------------------------------------------------------
// Controles personalizados
// ---------------------------------------------------------------------

enum GlifoTitulo { Minimizar, Maximizar, Restaurar, Fechar }

// Botão da barra de título (minimizar, maximizar/restaurar, fechar), com o desenho feito pixel a pixel
class BotaoTitulo : Control
{
    public GlifoTitulo Glifo { get; set; }
    bool pressionado;

    public BotaoTitulo()
    {
        SetStyle(ControlStyles.UserPaint | ControlStyles.AllPaintingInWmPaint |
                 ControlStyles.OptimizedDoubleBuffer | ControlStyles.ResizeRedraw, true);
        SetStyle(ControlStyles.Selectable, false);
        Size = new Size(16, 14);
    }

    protected override void OnMouseDown(MouseEventArgs e)
    {
        base.OnMouseDown(e);
        pressionado = true;
        Invalidate();
    }

    protected override void OnMouseUp(MouseEventArgs e)
    {
        base.OnMouseUp(e);
        pressionado = false;
        Invalidate();
    }

    protected override void OnMouseLeave(EventArgs e)
    {
        base.OnMouseLeave(e);
        if (pressionado)
        {
            pressionado = false;
            Invalidate();
        }
    }

    protected override void OnPaint(PaintEventArgs e)
    {
        var g = e.Graphics;
        g.Clear(Cl.Face);
        var r = new Rectangle(0, 0, Width, Height);
        if (pressionado)
            Bevel.Pressionado(g, r);
        else
            Bevel.Elevado(g, r);

        int d = pressionado ? 1 : 0; // o desenho "afunda" 1 pixel quando o botão é apertado
        using var preto = new SolidBrush(Color.Black);
        using var face = new SolidBrush(Cl.Face);

        switch (Glifo)
        {
            case GlifoTitulo.Minimizar:
                g.FillRectangle(preto, 4 + d, 9 + d, 6, 2);
                break;

            case GlifoTitulo.Maximizar:
                g.FillRectangle(preto, 3 + d, 3 + d, 9, 2);   // barra de título da janelinha
                g.FillRectangle(preto, 3 + d, 5 + d, 1, 5);   // lado esquerdo
                g.FillRectangle(preto, 11 + d, 5 + d, 1, 5);  // lado direito
                g.FillRectangle(preto, 3 + d, 9 + d, 9, 1);   // base
                break;

            case GlifoTitulo.Restaurar:
                // janelinha de trás
                g.FillRectangle(preto, 5 + d, 2 + d, 6, 2);
                g.FillRectangle(preto, 5 + d, 4 + d, 1, 1);
                g.FillRectangle(preto, 10 + d, 4 + d, 1, 3);
                g.FillRectangle(preto, 9 + d, 7 + d, 2, 1);
                // janelinha da frente
                g.FillRectangle(face, 3 + d, 5 + d, 6, 6);
                g.FillRectangle(preto, 3 + d, 5 + d, 6, 2);
                g.FillRectangle(preto, 3 + d, 7 + d, 1, 3);
                g.FillRectangle(preto, 8 + d, 7 + d, 1, 3);
                g.FillRectangle(preto, 3 + d, 10 + d, 6, 1);
                break;

            case GlifoTitulo.Fechar:
                for (int i = 0; i < 7; i++)
                {
                    g.FillRectangle(preto, 4 + d + i, 3 + d + i, 2, 1);
                    g.FillRectangle(preto, 10 + d - i, 3 + d + i, 2, 1);
                }
                break;
        }
    }
}

// Barra de título azul em degradê, com ícone e arrastar para mover a janela
class BarraTitulo : Panel
{
    public string Titulo { get; set; } = "";
    public bool Ativa { get; set; } = true;

    [DllImport("user32.dll")]
    static extern bool ReleaseCapture();

    [DllImport("user32.dll")]
    static extern IntPtr SendMessage(IntPtr hWnd, int msg, IntPtr wParam, IntPtr lParam);

    public BarraTitulo()
    {
        DoubleBuffered = true;
        ResizeRedraw = true;
    }

    protected override void OnPaint(PaintEventArgs e)
    {
        var g = e.Graphics;
        var r = ClientRectangle;
        if (r.Width <= 0 || r.Height <= 0)
            return;

        var cor1 = Ativa ? Cl.Titulo1 : Cl.TituloInativo1;
        var cor2 = Ativa ? Cl.Titulo2 : Cl.TituloInativo2;
        using (var pincel = new LinearGradientBrush(r, cor1, cor2, LinearGradientMode.Horizontal))
            g.FillRectangle(pincel, r);

        Icones.Desenhar(g, Icones.Calculadora, 3, (Height - 16) / 2);
        TextRenderer.DrawText(g, Titulo, Cl.FonteNegrito,
            new Rectangle(24, 0, Math.Max(10, Width - 24 - 64), Height),
            Ativa ? Color.White : Cl.Face,
            TextFormatFlags.Left | TextFormatFlags.VerticalCenter |
            TextFormatFlags.EndEllipsis | TextFormatFlags.NoPrefix | TextFormatFlags.SingleLine);
    }

    protected override void OnMouseDown(MouseEventArgs e)
    {
        base.OnMouseDown(e);
        if (e.Button == MouseButtons.Left && FindForm() is Form janela && janela.WindowState != FormWindowState.Maximized)
        {
            ReleaseCapture();
            SendMessage(janela.Handle, 0xA1 /* WM_NCLBUTTONDOWN */, (IntPtr)2 /* HTCAPTION */, IntPtr.Zero);
        }
    }
}

// Campo da barra de status, com borda "afundada" de 1 pixel
class CampoStatus : Label
{
    public CampoStatus()
    {
        AutoSize = false;
        TextAlign = ContentAlignment.MiddleLeft;
        Padding = new Padding(4, 0, 4, 0);
    }

    protected override void OnPaint(PaintEventArgs e)
    {
        base.OnPaint(e);
        var g = e.Graphics;
        int x1 = Width - 1, y1 = Height - 1;
        using var sombra = new Pen(Cl.Sombra);
        using var branco = new Pen(Color.White);
        g.DrawLine(sombra, 0, 0, x1 - 1, 0);
        g.DrawLine(sombra, 0, 0, 0, y1 - 1);
        g.DrawLine(branco, 0, y1, x1, y1);
        g.DrawLine(branco, x1, 0, x1, y1);
    }
}

// Desenho das três listras no canto da barra de status (apenas visual, sem interação).
// A janela é redimensionada pelas bordas, como sempre.
class CantoRedimensionar : Control
{
    public CantoRedimensionar()
    {
        SetStyle(ControlStyles.UserPaint | ControlStyles.AllPaintingInWmPaint |
                 ControlStyles.OptimizedDoubleBuffer | ControlStyles.ResizeRedraw, true);
        SetStyle(ControlStyles.Selectable, false);
        Size = new Size(16, 16);
    }

    protected override void OnPaint(PaintEventArgs e)
    {
        var g = e.Graphics;
        g.Clear(Cl.Face);

        using var sombra = new Pen(Cl.Sombra);
        using var branco = new Pen(Color.White);
        int w = Width - 2, h = Height - 2; // deixa 1 pixel de folga na borda
        foreach (int o in new[] { 4, 8, 12 })
        {
            g.DrawLine(sombra, w - o, h, w, h - o);                // listra escura
            g.DrawLine(branco, w - o + 1, h, w, h - o + 1);        // brilho ao lado
        }
    }

    // O mouse "atravessa" o desenho: clicar aqui não faz nada
    protected override void WndProc(ref Message m)
    {
        if (m.Msg == 0x84) // WM_NCHITTEST
        {
            m.Result = (IntPtr)(-1); // HTTRANSPARENT
            return;
        }
        base.WndProc(ref m);
    }
}

// ---------------------------------------------------------------------
// Janelas de diálogo no mesmo estilo (Sobre e Opções)
// ---------------------------------------------------------------------

// Divisor arrastável entre a área das pastas e os resultados, com relevo clássico
class DivisorClassico : Splitter
{
    public DivisorClassico()
    {
        Dock = DockStyle.Top;
        Height = 6;
        MinSize = 80;    // altura mínima da área das pastas
        MinExtra = 140;  // espaço mínimo que sobra para os resultados
        BackColor = Cl.Face;
    }

    protected override void OnPaint(PaintEventArgs e)
    {
        base.OnPaint(e);
        var g = e.Graphics;
        int y = Height / 2;
        using var sombra = new Pen(Cl.Sombra);
        using var branco = new Pen(Color.White);
        g.DrawLine(sombra, 4, y - 1, Width - 5, y - 1);
        g.DrawLine(branco, 4, y, Width - 5, y);
    }
}

// Abas no estilo clássico do Windows 98: relevo 3D com fundo cinza
class AbasClassicas : Panel
{
    const int AlturaAba = 22;

    readonly List<string> titulos = new();
    readonly List<Panel> paginas = new();
    int selecionada;

    public AbasClassicas()
    {
        DoubleBuffered = true;
        ResizeRedraw = true;
        BackColor = Cl.Face;
        Padding = new Padding(4, AlturaAba + 4, 4, 4); // reserva o espaço da fileira de abas e da moldura
    }

    // Cria uma aba nova e devolve a "página" onde os controles dela devem ser colocados
    public Panel AdicionarAba(string titulo)
    {
        var pagina = new Panel { Dock = DockStyle.Fill, BackColor = Cl.Face, Visible = paginas.Count == 0 };
        titulos.Add(titulo);
        paginas.Add(pagina);
        Controls.Add(pagina);
        Invalidate();
        return pagina;
    }

    void Selecionar(int indice)
    {
        if (indice < 0 || indice >= paginas.Count || indice == selecionada)
            return;

        paginas[selecionada].Visible = false;
        selecionada = indice;
        paginas[selecionada].Visible = true;
        Invalidate();
    }

    // Posição de cada aba: a selecionada é maior e cobre a moldura embaixo dela
    List<Rectangle> CalcularAbas()
    {
        var lista = new List<Rectangle>();
        int x = 4;
        for (int i = 0; i < titulos.Count; i++)
        {
            int largura = TextRenderer.MeasureText(titulos[i], Font).Width + 22;
            lista.Add(i == selecionada
                ? new Rectangle(x - 2, 0, largura + 4, AlturaAba + 2)
                : new Rectangle(x, 2, largura, AlturaAba - 1));
            x += largura;
        }
        return lista;
    }

    void DesenharAba(Graphics g, Rectangle r, string texto, bool ativa)
    {
        using var branco = new Pen(Color.White);
        using var claro = new Pen(Cl.Claro);
        using var sombra = new Pen(Cl.Sombra);
        using var preto = new Pen(Color.Black);
        using var face = new SolidBrush(Cl.Face);
        using var pixelBranco = new SolidBrush(Color.White);
        using var pixelPreto = new SolidBrush(Color.Black);

        int x0 = r.X, y0 = r.Y, x1 = r.Right - 1;
        int fundoAte = ativa ? r.Bottom - 1 : r.Bottom - 2;   // a aba ativa cobre a moldura; as outras não
        int lateraisAte = ativa ? AlturaAba : r.Bottom - 2;

        g.FillRectangle(face, x0 + 1, y0 + 1, r.Width - 2, fundoAte - y0);

        // esquerda e topo: claros
        g.DrawLine(branco, x0, y0 + 2, x0, lateraisAte);
        g.DrawLine(claro, x0 + 1, y0 + 2, x0 + 1, lateraisAte);
        g.DrawLine(branco, x0 + 2, y0, x1 - 2, y0);
        g.DrawLine(claro, x0 + 2, y0 + 1, x1 - 2, y0 + 1);
        g.FillRectangle(pixelBranco, x0 + 1, y0 + 1, 1, 1);

        // direita: escura
        g.DrawLine(preto, x1, y0 + 2, x1, lateraisAte);
        g.DrawLine(sombra, x1 - 1, y0 + 2, x1 - 1, lateraisAte);
        g.FillRectangle(pixelPreto, x1 - 1, y0 + 1, 1, 1);

        TextRenderer.DrawText(g, texto, Font,
            new Rectangle(x0, y0 + (ativa ? 0 : 1), r.Width, ativa ? AlturaAba - 1 : r.Height - 2),
            Color.Black,
            TextFormatFlags.HorizontalCenter | TextFormatFlags.VerticalCenter |
            TextFormatFlags.NoPrefix | TextFormatFlags.SingleLine);
    }

    protected override void OnPaint(PaintEventArgs e)
    {
        base.OnPaint(e);
        var g = e.Graphics;

        // moldura da página, em relevo (igual à dos botões)
        Bevel.Elevado(g, new Rectangle(0, AlturaAba, Width, Height - AlturaAba));

        var retangulos = CalcularAbas();
        for (int i = 0; i < retangulos.Count; i++)
            if (i != selecionada)
                DesenharAba(g, retangulos[i], titulos[i], false);

        // a selecionada por último, para cobrir a moldura embaixo dela
        if (selecionada < retangulos.Count)
            DesenharAba(g, retangulos[selecionada], titulos[selecionada], true);
    }

    protected override void OnMouseDown(MouseEventArgs e)
    {
        base.OnMouseDown(e);
        if (e.Button != MouseButtons.Left)
            return;

        var retangulos = CalcularAbas();
        for (int i = 0; i < retangulos.Count; i++)
            if (retangulos[i].Contains(e.Location))
            {
                Selecionar(i);
                return;
            }
    }
}

class JanelaClassica : Form
{
    protected readonly Panel Conteudo = new() { Dock = DockStyle.Fill };
    readonly BarraTitulo barra = new();
    readonly BotaoTitulo fechar = new() { Glifo = GlifoTitulo.Fechar };

    public JanelaClassica(string titulo)
    {
        Text = titulo;
        FormBorderStyle = FormBorderStyle.None;
        StartPosition = FormStartPosition.CenterParent;
        ShowInTaskbar = false;
        BackColor = Cl.Face;
        ForeColor = Color.Black;
        Font = Cl.Fonte;
        Padding = new Padding(4);
        DoubleBuffered = true;

        barra.Titulo = titulo;
        barra.Dock = DockStyle.Top;
        barra.Height = 20;
        barra.Controls.Add(fechar);
        barra.Resize += (_, _) => fechar.Location = new Point(barra.Width - 18, (barra.Height - 14) / 2);
        fechar.Click += (_, _) => { DialogResult = DialogResult.Cancel; Close(); };

        // O controle que preenche vem primeiro; a barra (adicionada por último) fica no topo
        Controls.Add(Conteudo);
        Controls.Add(barra);
    }

    protected override void OnPaint(PaintEventArgs e)
    {
        base.OnPaint(e);
        Bevel.Elevado(e.Graphics, new Rectangle(0, 0, Width, Height));
    }

    protected override bool ProcessCmdKey(ref Message msg, Keys keyData)
    {
        if (keyData == Keys.Escape)
        {
            DialogResult = DialogResult.Cancel;
            Close();
            return true;
        }
        return base.ProcessCmdKey(ref msg, keyData);
    }

    protected static void AbrirLink(string url)
    {
        try
        {
            Process.Start(new ProcessStartInfo(url) { UseShellExecute = true });
        }
        catch (Exception ex)
        {
            MessageBox.Show("Não foi possível abrir o link:\n" + url + "\n\n" + ex.Message,
                Info.Nome, MessageBoxButtons.OK, MessageBoxIcon.Warning);
        }
    }
}

// Tela "Sobre"
class SobreForm : JanelaClassica
{
    // Botão 3D com o ícone pequeno e o nome da rede social
    static Button BotaoRede(string texto, Bitmap icone, int x, int y) => new()
    {
        Text = texto,
        Image = icone,
        ImageAlign = ContentAlignment.MiddleCenter,
        TextAlign = ContentAlignment.MiddleCenter,
        TextImageRelation = TextImageRelation.ImageBeforeText,
        Location = new Point(x, y),
        Size = new Size(112, 28),
        FlatStyle = FlatStyle.Standard,
        Cursor = Cursors.Hand
    };

    public SobreForm() : base("Sobre o " + Info.Nome)
    {
        ClientSize = new Size(432, 470);

        var figura = new PictureBox
        {
            Image = Icones.Ampliar(Icones.Calculadora, 2),
            Location = new Point(16, 14),
            Size = new Size(32, 32)
        };
        var nome = new Label
        {
            Text = Info.Nome,
            Font = new Font("Microsoft Sans Serif", 12f, FontStyle.Bold),
            AutoSize = true,
            Location = new Point(58, 10)
        };
        var versao = new Label { Text = "Versão " + Info.Versao, AutoSize = true, Location = new Point(60, 34) };
        var descricao = new Label
        {
            Text = "Consolida o valor de notas fiscais eletrônicas (NF-e) a partir de arquivos XML, organizado por pasta.",
            AutoSize = false,
            Location = new Point(16, 62),
            Size = new Size(396, 32)
        };
        var credito = new Label
        {
            Text = Info.Credito,
            Font = Cl.FonteNegrito,
            AutoSize = false,
            Location = new Point(16, 98),
            Size = new Size(396, 32)
        };

        var redes = new GroupBox { Text = "Redes sociais", Location = new Point(16, 134), Size = new Size(396, 58) };
        var instagram = BotaoRede("Instagram", Icones.Instagram, 12, 20);
        var spotify = BotaoRede("Spotify", Icones.Spotify, 132, 20);
        instagram.Click += (_, _) => AbrirLink(Info.Instagram);
        spotify.Click += (_, _) => AbrirLink(Info.Spotify);
        redes.Controls.Add(instagram);
        redes.Controls.Add(spotify);

        var historicoRotulo = new Label { Text = "Histórico de versões:", AutoSize = true, Location = new Point(16, 202) };
        var historico = new TextBox
        {
            Multiline = true,
            ReadOnly = true,
            ScrollBars = ScrollBars.Vertical,
            BackColor = Color.White,
            Text = Info.Historico,
            Location = new Point(16, 220),
            Size = new Size(396, 182)
        };

        var ok = new Button { Text = "OK", Size = new Size(88, 26), Location = new Point(324, 412), FlatStyle = FlatStyle.Standard };
        ok.Click += (_, _) => Close();
        AcceptButton = ok;

        Conteudo.Controls.Add(figura);
        Conteudo.Controls.Add(nome);
        Conteudo.Controls.Add(versao);
        Conteudo.Controls.Add(descricao);
        Conteudo.Controls.Add(credito);
        Conteudo.Controls.Add(redes);
        Conteudo.Controls.Add(historicoRotulo);
        Conteudo.Controls.Add(historico);
        Conteudo.Controls.Add(ok);
    }
}

// Tela "Opções": colunas, tags do XML, aparência e comportamento
class OpcoesForm : JanelaClassica
{
    static readonly (string Texto, float Valor)[] Fontes =
    {
        ("Pequena (8)", 8f), ("Padrão (8,25)", 8.25f), ("Média (9)", 9f), ("Grande (10)", 10f)
    };

    static readonly (string Texto, int Valor)[] Alturas =
    {
        ("Compacta (20)", 20), ("Média (24)", 24), ("Grande (28)", 28)
    };

    static readonly (string Texto, string Formato)[] Datas =
    {
        ("15/03/2024   (dd/mm/aaaa)", "dd/MM/yyyy"),
        ("15/03/24   (dd/mm/aa)", "dd/MM/yy"),
        ("2024-03-15   (aaaa-mm-dd)", "yyyy-MM-dd"),
        ("15-03-2024   (dd-mm-aaaa)", "dd-MM-yyyy")
    };

    public Config Resultado { get; private set; }

    Config cfg;
    List<ColunaXml> sugestoesDisponiveis = new();
    List<string> idsLista = new();

    readonly CheckedListBox colunasLista = new() { CheckOnClick = true, IntegralHeight = false };
    readonly ComboBox sugestoesCb = NovoCombo(12, 40, 300);
    readonly TextBox tituloTb = new() { Location = new Point(12, 114), Size = new Size(160, 21) };
    readonly TextBox caminhoTb = new() { Location = new Point(182, 114), Size = new Size(236, 21) };
    readonly ComboBox esquemaCb = NovoCombo(10, 32, 260);
    readonly ComboBox fonteCb = NovoCombo(10, 84, 260);
    readonly ComboBox alturaCb = NovoCombo(10, 136, 260);
    readonly ComboBox dataCb = NovoCombo(10, 100, 280);
    readonly ComboBox colunasPastasCb = NovoCombo(10, 188, 260);
    readonly CheckBox alternadasCk = NovoCheck("Alternar a cor das linhas de pasta", 10, 232);
    readonly CheckBox negritoCk = NovoCheck("Mostrar os nomes das pastas em negrito", 10, 258);
    readonly CheckBox statusCk = NovoCheck("Mostrar a barra de status", 10, 284);
    readonly CheckBox zeradasCk = NovoCheck("Notas de R$ 0,00 começam desmarcadas", 10, 10);
    readonly CheckBox recolhidasCk = NovoCheck("Pastas começam recolhidas (fechadas)", 10, 32);
    readonly CheckBox subpastasCk = NovoCheck("Procurar os XMLs também nas subpastas", 10, 54);
    readonly CheckBox emissorCk = NovoCheck("Só deixar marcadas as notas emitidas por:", 12, 18);
    readonly TextBox emissorTb = new() { Location = new Point(12, 42), Size = new Size(404, 21) };
    readonly TextBox destinoTb = new() { Location = new Point(12, 42), Size = new Size(312, 21) };

    static ComboBox NovoCombo(int x, int y, int largura) => new()
    {
        DropDownStyle = ComboBoxStyle.DropDownList,
        Location = new Point(x, y),
        Size = new Size(largura, 21)
    };

    static CheckBox NovoCheck(string texto, int x, int y) => new()
    {
        Text = texto,
        Location = new Point(x, y),
        Size = new Size(410, 20),
        FlatStyle = FlatStyle.Standard
    };

    static Label NovoRotulo(string texto, int x, int y, int largura = 430, int altura = 16) => new()
    {
        Text = texto,
        AutoSize = false,
        Location = new Point(x, y),
        Size = new Size(largura, altura)
    };

    static Button NovoBotao(string texto, int x, int y, int largura, int altura = 26) => new()
    {
        Text = texto,
        Location = new Point(x, y),
        Size = new Size(largura, altura),
        FlatStyle = FlatStyle.Standard
    };

    public OpcoesForm(Config atual) : base("Opções")
    {
        cfg = atual.Clonar();
        Resultado = cfg;
        ClientSize = new Size(486, 510);

        var abas = new AbasClassicas { Location = new Point(6, 6), Size = new Size(466, 430) };

        // ----- Aba 1: colunas e tags do XML -----
        var paginaColunas = abas.AdicionarAba("Colunas");
        paginaColunas.Controls.Add(NovoRotulo("Marque as colunas que você quer ver. A ordem da lista é a ordem na tabela (a coluna \"Pasta / nota\" sempre aparece primeiro):", 10, 8, 430, 32));
        colunasLista.Location = new Point(10, 44);
        colunasLista.Size = new Size(340, 130);
        paginaColunas.Controls.Add(colunasLista);

        var subirBtn = NovoBotao("Subir", 358, 44, 82, 24);
        var descerBtn = NovoBotao("Descer", 358, 72, 82, 24);
        subirBtn.Click += (_, _) => MoverColuna(-1);
        descerBtn.Click += (_, _) => MoverColuna(1);
        paginaColunas.Controls.Add(subirBtn);
        paginaColunas.Controls.Add(descerBtn);

        var removerExtraBtn = NovoBotao("Remover coluna extra selecionada", 10, 178, 230, 24);
        removerExtraBtn.Click += (_, _) => RemoverExtra();
        paginaColunas.Controls.Add(removerExtraBtn);
        var dica = NovoRotulo("Dica: você também pode arrastar os títulos das colunas na própria tabela.", 250, 176, 190, 30);
        dica.ForeColor = Cl.Desabilitado;
        paginaColunas.Controls.Add(dica);

        var grupoTags = new GroupBox { Text = "Adicionar informação do XML como coluna", Location = new Point(10, 212), Size = new Size(430, 176) };
        grupoTags.Controls.Add(NovoRotulo("Sugestões de tags prontas:", 12, 22, 300));
        grupoTags.Controls.Add(sugestoesCb);
        var adicionarSugBtn = NovoBotao("Adicionar", 320, 38, 98, 24);
        adicionarSugBtn.Click += (_, _) => AdicionarSugestao();
        grupoTags.Controls.Add(adicionarSugBtn);

        grupoTags.Controls.Add(NovoRotulo("Ou crie a sua própria coluna:", 12, 76, 300));
        grupoTags.Controls.Add(NovoRotulo("Título da coluna", 12, 96, 160));
        grupoTags.Controls.Add(tituloTb);
        grupoTags.Controls.Add(NovoRotulo("Tag ou caminho no XML", 182, 96, 236));
        grupoTags.Controls.Add(caminhoTb);
        var exemplos = NovoRotulo("Exemplos:   vFrete     dest/CNPJ     infNFe/@Id", 12, 142, 300);
        exemplos.ForeColor = Cl.Desabilitado;
        grupoTags.Controls.Add(exemplos);
        var adicionarPersBtn = NovoBotao("Adicionar", 320, 142, 98, 24);
        adicionarPersBtn.Click += (_, _) => AdicionarPersonalizada();
        grupoTags.Controls.Add(adicionarPersBtn);
        paginaColunas.Controls.Add(grupoTags);

        // ----- Aba 2: aparência -----
        var paginaAparencia = abas.AdicionarAba("Aparência");
        paginaAparencia.Controls.Add(NovoRotulo("Esquema de cores (barra de título e seleção):", 10, 14));
        paginaAparencia.Controls.Add(esquemaCb);
        paginaAparencia.Controls.Add(NovoRotulo("Tamanho da letra:", 10, 66));
        paginaAparencia.Controls.Add(fonteCb);
        paginaAparencia.Controls.Add(NovoRotulo("Altura das linhas da tabela:", 10, 118));
        paginaAparencia.Controls.Add(alturaCb);
        paginaAparencia.Controls.Add(NovoRotulo("Colunas na lista de pastas e arquivos:", 10, 170));
        paginaAparencia.Controls.Add(colunasPastasCb);
        paginaAparencia.Controls.Add(alternadasCk);
        paginaAparencia.Controls.Add(negritoCk);
        paginaAparencia.Controls.Add(statusCk);

        // ----- Aba 3: comportamento -----
        var paginaComportamento = abas.AdicionarAba("Comportamento");
        paginaComportamento.Controls.Add(zeradasCk);
        paginaComportamento.Controls.Add(recolhidasCk);
        paginaComportamento.Controls.Add(subpastasCk);
        paginaComportamento.Controls.Add(NovoRotulo("Formato da data de emissão:", 10, 82));
        paginaComportamento.Controls.Add(dataCb);

        var grupoEmissor = new GroupBox { Text = "Emissor das notas", Location = new Point(10, 134), Size = new Size(430, 88) };
        grupoEmissor.Controls.Add(emissorCk);
        grupoEmissor.Controls.Add(emissorTb);
        var ajudaEmissor = NovoRotulo("Nome (xNome), nome fantasia (xFant) ou CNPJ do emitente. Use ; para vários.", 12, 68, 408, 14);
        ajudaEmissor.ForeColor = Cl.Desabilitado;
        grupoEmissor.Controls.Add(ajudaEmissor);
        paginaComportamento.Controls.Add(grupoEmissor);

        var grupoConcluida = new GroupBox { Text = "Mover pastas", Location = new Point(10, 230), Size = new Size(430, 88) };
        grupoConcluida.Controls.Add(NovoRotulo("Pasta de destino do botão com a seta (ao lado da caixa de cada pasta):", 12, 20, 408, 16));
        grupoConcluida.Controls.Add(destinoTb);
        var procurarBtn = NovoBotao("Procurar...", 330, 40, 88, 24);
        procurarBtn.Click += (_, _) => EscolherDestino();
        grupoConcluida.Controls.Add(procurarBtn);
        var ajudaConcluida = NovoRotulo("Clique de novo no botão para devolver a pasta ao local de onde ela saiu.", 12, 68, 408, 14);
        ajudaConcluida.ForeColor = Cl.Desabilitado;
        grupoConcluida.Controls.Add(ajudaConcluida);
        paginaComportamento.Controls.Add(grupoConcluida);

        paginaComportamento.Controls.Add(NovoRotulo(
            "Colunas e aparência mudam na hora. As demais opções valem na próxima vez que você clicar em Somar.",
            10, 330, 430, 32));

        // Listas de escolha
        esquemaCb.Items.AddRange(Cl.Esquemas.Select(x => (object)x.Nome).ToArray());
        fonteCb.Items.AddRange(Fontes.Select(x => (object)x.Texto).ToArray());
        alturaCb.Items.AddRange(Alturas.Select(x => (object)x.Texto).ToArray());
        dataCb.Items.AddRange(Datas.Select(x => (object)x.Texto).ToArray());
        colunasPastasCb.Items.AddRange(new object[] { "1 coluna", "2 colunas", "3 colunas" });

        // ----- Botões -----
        var padraoBtn = NovoBotao("Restaurar padrão", 6, 446, 124);
        var okBtn = NovoBotao("OK", 300, 446, 84);
        var cancelarBtn = NovoBotao("Cancelar", 390, 446, 84);
        padraoBtn.Click += (_, _) => RestaurarPadrao();
        okBtn.Click += (_, _) => Confirmar();
        cancelarBtn.Click += (_, _) => { DialogResult = DialogResult.Cancel; Close(); };
        AcceptButton = okBtn;

        Conteudo.Controls.Add(abas);
        Conteudo.Controls.Add(padraoBtn);
        Conteudo.Controls.Add(okBtn);
        Conteudo.Controls.Add(cancelarBtn);

        PreencherControles();
    }

    // ---------- colunas ----------

    void AtualizarListaColunas(string? selecionar = null)
    {
        idsLista = cfg.IdsEmOrdem();
        colunasLista.Items.Clear();
        foreach (var id in idsLista)
            colunasLista.Items.Add(cfg.RotuloColuna(id), cfg.EstaVisivel(id));

        if (selecionar != null)
        {
            int i = idsLista.IndexOf(selecionar);
            if (i >= 0)
                colunasLista.SelectedIndex = i;
        }
    }

    // Guarda no cfg o que está marcado na lista (antes de recriar a lista ou fechar)
    void SincronizarChecks()
    {
        for (int i = 0; i < idsLista.Count && i < colunasLista.Items.Count; i++)
            cfg.DefinirVisivel(idsLista[i], colunasLista.GetItemChecked(i));
    }

    void MoverColuna(int delta)
    {
        int i = colunasLista.SelectedIndex;
        int j = i + delta;
        if (i < 0 || j < 0 || j >= idsLista.Count)
            return;

        SincronizarChecks();
        var ids = cfg.IdsEmOrdem();
        (ids[i], ids[j]) = (ids[j], ids[i]);
        cfg.OrdemColunas = ids;
        AtualizarListaColunas(ids[j]);
    }

    void AtualizarSugestoes()
    {
        sugestoesDisponiveis = Sugestoes.Todas.Where(s => !cfg.Extras.Any(x => x.Id == s.Id)).ToList();
        sugestoesCb.Items.Clear();
        sugestoesCb.Items.AddRange(sugestoesDisponiveis.Select(s => (object)(s.Titulo + "   [" + s.Caminho + "]")).ToArray());
        if (sugestoesCb.Items.Count > 0)
            sugestoesCb.SelectedIndex = 0;
    }

    void AdicionarSugestao()
    {
        int i = sugestoesCb.SelectedIndex;
        if (i < 0 || i >= sugestoesDisponiveis.Count)
            return;

        var s = sugestoesDisponiveis[i];
        SincronizarChecks();
        cfg.Extras.Add(new ColunaXml { Id = s.Id, Titulo = s.Titulo, Caminho = s.Caminho, Numerica = s.Numerica, Visivel = true });
        AtualizarListaColunas("x:" + s.Id);
        AtualizarSugestoes();
    }

    void AdicionarPersonalizada()
    {
        var titulo = tituloTb.Text.Trim();
        var caminho = caminhoTb.Text.Trim();
        if (titulo.Length == 0 || caminho.Length == 0)
        {
            MessageBox.Show("Preencha o título da coluna e a tag (ou caminho) do XML.",
                "Opções", MessageBoxButtons.OK, MessageBoxIcon.Information);
            return;
        }

        SincronizarChecks();
        var id = "x" + Guid.NewGuid().ToString("N")[..8];
        cfg.Extras.Add(new ColunaXml { Id = id, Titulo = titulo, Caminho = caminho, Visivel = true });
        tituloTb.Clear();
        caminhoTb.Clear();
        AtualizarListaColunas("x:" + id);
        AtualizarSugestoes();
    }

    void RemoverExtra()
    {
        int i = colunasLista.SelectedIndex;
        if (i < 0 || i >= idsLista.Count || !idsLista[i].StartsWith("x:"))
        {
            MessageBox.Show("Selecione uma coluna extra na lista. As colunas padrão podem ser apenas ocultadas (desmarcadas).",
                "Opções", MessageBoxButtons.OK, MessageBoxIcon.Information);
            return;
        }

        SincronizarChecks();
        var id = idsLista[i][2..];
        cfg.Extras.RemoveAll(x => x.Id == id);
        cfg.OrdemColunas.Remove("x:" + id);
        AtualizarListaColunas();
        AtualizarSugestoes();
    }

    void EscolherDestino()
    {
        var dlg = new Microsoft.Win32.OpenFolderDialog { Title = "Escolha a pasta de destino das pastas concluídas" };
        if (Directory.Exists(destinoTb.Text))
            dlg.InitialDirectory = destinoTb.Text;
        if (dlg.ShowDialog() == true)
            destinoTb.Text = dlg.FolderName;
    }

    // ---------- preencher / confirmar ----------

    void RestaurarPadrao()
    {
        // mantém o que não é "opção": pastas concluídas, pastas movidas e altura do divisor
        var concluidas = cfg.PastasConcluidas;
        var movidas = cfg.PastasMovidas;
        var altura = cfg.AlturaPastas;
        cfg = new Config { PastasConcluidas = concluidas, PastasMovidas = movidas, AlturaPastas = altura };
        Resultado = cfg;
        PreencherControles();
    }

    void PreencherControles()
    {
        AtualizarListaColunas();
        AtualizarSugestoes();

        int e = Array.FindIndex(Cl.Esquemas, x => x.Nome == cfg.EsquemaTitulo);
        esquemaCb.SelectedIndex = e < 0 ? 0 : e;

        int f = Array.FindIndex(Fontes, x => Math.Abs(x.Valor - cfg.TamanhoFonte) < 0.01f);
        fonteCb.SelectedIndex = f < 0 ? 1 : f;

        int a = Array.FindIndex(Alturas, x => x.Valor == cfg.AlturaLinha);
        alturaCb.SelectedIndex = a < 0 ? 0 : a;

        int d = Array.FindIndex(Datas, x => x.Formato == cfg.FormatoData);
        dataCb.SelectedIndex = d < 0 ? 0 : d;

        alternadasCk.Checked = cfg.LinhasAlternadas;
        negritoCk.Checked = cfg.PastasEmNegrito;
        statusCk.Checked = cfg.MostrarBarraStatus;
        colunasPastasCb.SelectedIndex = Math.Clamp(cfg.ColunasPastas, 1, 3) - 1;
        zeradasCk.Checked = cfg.ZeradasDesmarcadas;
        recolhidasCk.Checked = cfg.PastasRecolhidas;
        subpastasCk.Checked = cfg.IncluirSubpastas;
        emissorCk.Checked = cfg.FiltrarEmissor;
        emissorTb.Text = cfg.EmissorFiltro;
        destinoTb.Text = cfg.PastaDestinoConcluidas;
    }

    void Confirmar()
    {
        if (emissorCk.Checked && emissorTb.Text.Trim().Length == 0)
        {
            MessageBox.Show("Digite o nome ou o CNPJ do emissor, ou desmarque a opção de filtrar por emissor.",
                "Opções", MessageBoxButtons.OK, MessageBoxIcon.Information);
            return;
        }
        var destino = destinoTb.Text.Trim();
        if (destino.Length > 0 && !Directory.Exists(destino))
        {
            MessageBox.Show("A pasta de destino não existe. Escolha outra com o botão Procurar, ou deixe o campo vazio.",
                "Opções", MessageBoxButtons.OK, MessageBoxIcon.Information);
            return;
        }

        SincronizarChecks();
        cfg.EsquemaTitulo = Cl.Esquemas[Math.Max(0, esquemaCb.SelectedIndex)].Nome;
        cfg.TamanhoFonte = Fontes[Math.Max(0, fonteCb.SelectedIndex)].Valor;
        cfg.AlturaLinha = Alturas[Math.Max(0, alturaCb.SelectedIndex)].Valor;
        cfg.FormatoData = Datas[Math.Max(0, dataCb.SelectedIndex)].Formato;
        cfg.LinhasAlternadas = alternadasCk.Checked;
        cfg.PastasEmNegrito = negritoCk.Checked;
        cfg.MostrarBarraStatus = statusCk.Checked;
        cfg.ColunasPastas = Math.Max(0, colunasPastasCb.SelectedIndex) + 1;
        cfg.ZeradasDesmarcadas = zeradasCk.Checked;
        cfg.PastasRecolhidas = recolhidasCk.Checked;
        cfg.IncluirSubpastas = subpastasCk.Checked;
        cfg.FiltrarEmissor = emissorCk.Checked;
        cfg.EmissorFiltro = emissorTb.Text.Trim();
        cfg.PastaDestinoConcluidas = destinoTb.Text.Trim();

        Resultado = cfg;
        DialogResult = DialogResult.OK;
        Close();
    }
}

// ---------------------------------------------------------------------
// Janela principal
// ---------------------------------------------------------------------

class MainForm : Form
{
    static readonly CultureInfo PtBr = new("pt-BR");

    const TextFormatFlags FlagsEsq = TextFormatFlags.Left | TextFormatFlags.VerticalCenter |
        TextFormatFlags.EndEllipsis | TextFormatFlags.NoPrefix | TextFormatFlags.SingleLine;

    const int CaixaX = 43;                       // caixa de seleção das notas, dentro da célula
    const int GrupoCaixaX = 4;                   // caixa "concluída" da pasta
    const int BotaoMoverX = 21;                  // botão de mover a pasta (ao lado direito da caixa)
    const int BotaoMoverLargura = 20;
    const string ChaveAvulsos = "<xmls-avulsos>"; // identifica o grupo dos XMLs avulsos

    Config cfg = Config.Carregar();

    readonly BarraTitulo barraTitulo = new() { Titulo = "Soma XMLs" };
    readonly BotaoTitulo minBtn = new() { Glifo = GlifoTitulo.Minimizar };
    readonly BotaoTitulo maxBtn = new() { Glifo = GlifoTitulo.Maximizar };
    readonly BotaoTitulo fecharBtn = new() { Glifo = GlifoTitulo.Fechar };

    readonly Button adicionarBtn = NovoBotao("Adicionar pastas", Icones.PastaMais, 138);
    readonly Button xmlsBtn = NovoBotao("Adicionar XMLs", Icones.Documento, 122);
    readonly Button removerBtn = NovoBotao("Remover", Icones.XVermelho, 90);
    readonly Button limparBtn = NovoBotao("Limpar", Icones.Lixeira, 82);
    readonly Button somarBtn = NovoBotao("Somar", Icones.Calculadora, 90);
    readonly Button opcoesBtn = NovoBotao("Opções", Icones.Engrenagem, 88);
    readonly Button sobreBtn = NovoBotao("Sobre", Icones.Informacao, 80);

    readonly Panel grupoHost = new() { Dock = DockStyle.Top, Height = 146, Padding = new Padding(2, 4, 2, 6) };
    readonly DivisorClassico divisor = new();
    readonly GroupBox grupoPastas = new();
    readonly Panel listaPainel = new();
    readonly ListBox pastasLb = new()
    {
        SelectionMode = SelectionMode.MultiExtended,
        BorderStyle = BorderStyle.None,
        IntegralHeight = false,
        DrawMode = DrawMode.OwnerDrawFixed,
        ItemHeight = 20,
        BackColor = Color.White,
        Dock = DockStyle.Fill
    };
    readonly Label vazioPastasLbl = new();
    readonly DataGridView detalhes = new();
    readonly Label vazioLbl = new();
    readonly Panel statusPainel = new() { Dock = DockStyle.Bottom, Height = 24, Padding = new Padding(0, 2, 0, 0) };
    readonly CampoStatus campoStatus = new();
    readonly CampoStatus campoNotas = new();
    readonly CampoStatus campoTotal = new();
    readonly ToolTip dicaCaminho = new();
    readonly ToolTip dicaTabela = new();
    string dicaTabelaTexto = "";

    string? ultimaPasta;
    bool temResultados;
    bool montandoColunas;
    bool pesosAlterados;     // a largura de alguma coluna mudou e ainda não foi salva
    int guiaX = -1;          // posição da linha-guia enquanto se arrasta a borda de uma coluna (-1 = nenhuma)
    int dicaIndice = -2;
    Dictionary<string, bool>? abertasSalvas; // pastas abertas, guardadas durante uma nova leitura dos XMLs
    string? ordenarPor;      // id da coluna usada para ordenar (null = ordem original)
    bool crescente = true;
    readonly List<GrupoDetalhe> grupos = new();
    readonly List<string> idsColunas = new();   // ids das colunas, na ordem de criação
    List<PastaResultado> resultado = new();
    List<NotaXml> todasNotas = new();

    static Button NovoBotao(string texto, Bitmap? icone, int largura)
    {
        var b = new Button
        {
            Text = texto,
            Size = new Size(largura, 28),
            FlatStyle = FlatStyle.Standard,
            UseVisualStyleBackColor = true,
            TextAlign = ContentAlignment.MiddleCenter
        };
        if (icone != null)
        {
            b.Image = icone;
            b.ImageAlign = ContentAlignment.MiddleCenter;
            b.TextImageRelation = TextImageRelation.ImageBeforeText;
        }
        return b;
    }

    public MainForm()
    {
        Cl.AplicarEsquema(cfg.EsquemaTitulo);
        Cl.DefinirFonte(cfg.TamanhoFonte);

        Text = "Soma XMLs";
        // Ícone da janela: o mesmo do .exe (somaxml98.ico); se não achar, usa o desenhado no código
        try { Icon = System.Drawing.Icon.ExtractAssociatedIcon(Application.ExecutablePath) ?? Icones.CriarIcone(Icones.Calculadora); }
        catch { Icon = Icones.CriarIcone(Icones.Calculadora); }
        FormBorderStyle = FormBorderStyle.None;
        StartPosition = FormStartPosition.CenterScreen;
        BackColor = Cl.Face;
        ForeColor = Color.Black;
        Font = Cl.Fonte;
        Padding = new Padding(4);
        ClientSize = new Size(920, 620);
        MinimumSize = new Size(780, 460);
        DoubleBuffered = true;
        ResizeRedraw = true;
        AcceptButton = somarBtn;

        // ---------- Barra de título ----------
        barraTitulo.Dock = DockStyle.Top;
        barraTitulo.Height = 20;
        barraTitulo.Controls.Add(minBtn);
        barraTitulo.Controls.Add(maxBtn);
        barraTitulo.Controls.Add(fecharBtn);
        barraTitulo.Resize += (_, _) => PosicionarBotoesTitulo();
        barraTitulo.DoubleClick += (_, _) => AlternarMaximizar();
        minBtn.Click += (_, _) => WindowState = FormWindowState.Minimized;
        maxBtn.Click += (_, _) => AlternarMaximizar();
        fecharBtn.Click += (_, _) => Close();
        Activated += (_, _) => { barraTitulo.Ativa = true; barraTitulo.Invalidate(); };
        Deactivate += (_, _) => { barraTitulo.Ativa = false; barraTitulo.Invalidate(); };

        // ---------- Barra de ferramentas ----------
        var toolbar = new Panel { Dock = DockStyle.Top, Height = 38 };
        adicionarBtn.Location = new Point(2, 5);
        xmlsBtn.Location = new Point(adicionarBtn.Right + 4, 5);
        removerBtn.Location = new Point(xmlsBtn.Right + 4, 5);
        limparBtn.Location = new Point(removerBtn.Right + 4, 5);
        var separador = new Label
        {
            BorderStyle = BorderStyle.Fixed3D,
            AutoSize = false,
            Width = 2,
            Height = 26,
            Location = new Point(limparBtn.Right + 8, 6)
        };
        somarBtn.Location = new Point(separador.Right + 8, 5);

        var direitaHost = new Panel { Dock = DockStyle.Right, Width = 182 };
        opcoesBtn.Location = new Point(2, 5);
        sobreBtn.Location = new Point(opcoesBtn.Right + 4, 5);
        direitaHost.Controls.Add(opcoesBtn);
        direitaHost.Controls.Add(sobreBtn);

        toolbar.Controls.Add(adicionarBtn);
        toolbar.Controls.Add(xmlsBtn);
        toolbar.Controls.Add(removerBtn);
        toolbar.Controls.Add(limparBtn);
        toolbar.Controls.Add(separador);
        toolbar.Controls.Add(somarBtn);
        toolbar.Controls.Add(direitaHost);
        toolbar.Paint += (_, e) =>
        {
            using var sombra = new Pen(Cl.Sombra);
            using var branco = new Pen(Color.White);
            e.Graphics.DrawLine(sombra, 0, toolbar.Height - 2, toolbar.Width, toolbar.Height - 2);
            e.Graphics.DrawLine(branco, 0, toolbar.Height - 1, toolbar.Width, toolbar.Height - 1);
        };

        // ---------- Pastas e arquivos (caixa de grupo + lista afundada) ----------
        grupoHost.Height = Math.Clamp(cfg.AlturaPastas, 80, 700);
        grupoPastas.Dock = DockStyle.Fill;
        grupoPastas.Text = "Pastas e arquivos";
        grupoPastas.Padding = new Padding(6, 2, 6, 6);

        listaPainel.Dock = DockStyle.Fill;
        listaPainel.BorderStyle = BorderStyle.Fixed3D;
        listaPainel.BackColor = Color.White;

        vazioPastasLbl.Dock = DockStyle.Fill;
        vazioPastasLbl.Text = "Arraste pastas ou arquivos XML do Explorador para cá\nou use os botões \"Adicionar pastas\" e \"Adicionar XMLs\".";
        vazioPastasLbl.TextAlign = ContentAlignment.MiddleCenter;
        vazioPastasLbl.ForeColor = Cl.Desabilitado;
        vazioPastasLbl.BackColor = Color.White;

        listaPainel.Controls.Add(vazioPastasLbl); // por cima da lista enquanto ela estiver vazia
        listaPainel.Controls.Add(pastasLb);
        grupoPastas.Controls.Add(listaPainel);
        grupoHost.Controls.Add(grupoPastas);

        // Divisor: arraste para dar mais (ou menos) espaço à lista de pastas
        divisor.SplitterMoved += (_, _) => { cfg.AlturaPastas = grupoHost.Height; cfg.Salvar(); };

        // ---------- Resultados ----------
        var resultadosHost = new Panel { Dock = DockStyle.Fill, Padding = new Padding(2, 0, 2, 4) };
        var resultadosPainel = new Panel { Dock = DockStyle.Fill, BorderStyle = BorderStyle.Fixed3D, BackColor = Color.White };

        EstilizarGrade(detalhes);
        AplicarEstiloGrade();
        detalhes.ShowCellToolTips = false; // as dicas da tabela são mostradas pelo próprio programa

        vazioLbl.Dock = DockStyle.Fill;
        vazioLbl.Text = "Os resultados aparecem aqui depois de somar.";
        vazioLbl.TextAlign = ContentAlignment.MiddleCenter;
        vazioLbl.ForeColor = Cl.Desabilitado;
        vazioLbl.BackColor = Color.White;

        resultadosPainel.Controls.Add(vazioLbl);
        resultadosPainel.Controls.Add(detalhes);
        resultadosHost.Controls.Add(resultadosPainel);

        // ---------- Barra de status ----------
        campoStatus.Dock = DockStyle.Fill;
        campoNotas.Dock = DockStyle.Right;
        campoNotas.Width = 150;
        campoTotal.Dock = DockStyle.Right;
        campoTotal.Width = 210;
        var canto = new CantoRedimensionar { Dock = DockStyle.Right, Width = 16 };
        statusPainel.Controls.Add(campoStatus); // preenche o resto
        statusPainel.Controls.Add(campoNotas);
        statusPainel.Controls.Add(campoTotal);
        statusPainel.Controls.Add(canto);       // o último adicionado fica na ponta direita
        statusPainel.Visible = cfg.MostrarBarraStatus;

        // A ordem importa: o controle que preenche vem primeiro; o último adicionado fica no topo.
        // O divisor fica logo abaixo da área das pastas e redimensiona essa área.
        Controls.Add(resultadosHost);
        Controls.Add(statusPainel);
        Controls.Add(divisor);
        Controls.Add(grupoHost);
        Controls.Add(toolbar);
        Controls.Add(barraTitulo);

        // ---------- Eventos ----------
        adicionarBtn.Click += AdicionarPastas;
        xmlsBtn.Click += AdicionarXmls;
        removerBtn.Click += (_, _) => RemoverSelecionadas();
        limparBtn.Click += (_, _) => { pastasLb.Items.Clear(); AtualizarPastas(); };
        somarBtn.Click += (_, _) => ExecutarSoma(false);
        opcoesBtn.Click += (_, _) => AbrirOpcoes();
        sobreBtn.Click += (_, _) => AbrirSobre();

        pastasLb.DrawItem += DesenharPasta;
        pastasLb.MouseMove += ListaMouseMove;
        pastasLb.SizeChanged += (_, _) => AjustarColunasLista();
        pastasLb.KeyDown += (_, e) => { if (e.KeyCode == Keys.Delete) RemoverSelecionadas(); };

        detalhes.CellMouseClick += DetalhesMouseClick;
        detalhes.CellMouseDoubleClick += DetalhesDuploClique;
        detalhes.ColumnHeaderMouseClick += ColunaClicada;
        detalhes.ColumnDisplayIndexChanged += ColunaReordenada;
        detalhes.MouseDown += TabelaMouseDown;
        detalhes.MouseMove += TabelaMouseMoveGuia;
        detalhes.MouseUp += TabelaMouseUp;
        detalhes.Paint += TabelaPaint;
        detalhes.CellPainting += DesenharColunaNome;
        detalhes.CellMouseMove += TabelaMouseMove;
        detalhes.CellMouseLeave += (_, _) => LimparDicaTabela();

        // Arrastar pastas ou XMLs do Explorador: vale para a lista e para as áreas vazias da janela
        foreach (var alvo in new Control[] { this, grupoPastas, listaPainel, pastasLb, vazioPastasLbl, resultadosPainel, detalhes, vazioLbl })
            HabilitarArrastar(alvo);

        AjustarColunasLista();
        AtualizarPastas();
        MostrarResultados();
        campoStatus.Text = "Pronto.";
    }

    // ---------- Janela sem moldura: borda, redimensionar, maximizar ----------

    protected override void OnPaint(PaintEventArgs e)
    {
        base.OnPaint(e);
        Bevel.Elevado(e.Graphics, new Rectangle(0, 0, Width, Height));
    }

    // Permite redimensionar pelas bordas da janela (que não tem moldura do sistema)
    protected override void WndProc(ref Message m)
    {
        base.WndProc(ref m);
        if (m.Msg == 0x84 && m.Result.ToInt32() == 1 && WindowState == FormWindowState.Normal) // WM_NCHITTEST / HTCLIENT
        {
            long lp = m.LParam.ToInt64();
            var p = PointToClient(new Point((short)(lp & 0xFFFF), (short)((lp >> 16) & 0xFFFF)));
            const int borda = 6;
            bool esq = p.X < borda;
            bool dir = p.X >= ClientSize.Width - borda;
            bool topo = p.Y < borda;
            bool baixo = p.Y >= ClientSize.Height - borda;

            if (topo && esq) m.Result = (IntPtr)13;        // HTTOPLEFT
            else if (topo && dir) m.Result = (IntPtr)14;   // HTTOPRIGHT
            else if (baixo && esq) m.Result = (IntPtr)16;  // HTBOTTOMLEFT
            else if (baixo && dir) m.Result = (IntPtr)17;  // HTBOTTOMRIGHT
            else if (esq) m.Result = (IntPtr)10;           // HTLEFT
            else if (dir) m.Result = (IntPtr)11;           // HTRIGHT
            else if (topo) m.Result = (IntPtr)12;          // HTTOP
            else if (baixo) m.Result = (IntPtr)15;         // HTBOTTOM
        }
    }

    void PosicionarBotoesTitulo()
    {
        int y = (barraTitulo.Height - 14) / 2;
        fecharBtn.Location = new Point(barraTitulo.Width - 2 - 16, y);
        maxBtn.Location = new Point(fecharBtn.Left - 2 - 16, y);
        minBtn.Location = new Point(maxBtn.Left - 16, y);
    }

    void AlternarMaximizar()
    {
        if (WindowState == FormWindowState.Maximized)
        {
            WindowState = FormWindowState.Normal;
        }
        else
        {
            MaximizedBounds = Screen.FromControl(this).WorkingArea; // não cobrir a barra de tarefas
            WindowState = FormWindowState.Maximized;
        }
        maxBtn.Glifo = WindowState == FormWindowState.Maximized ? GlifoTitulo.Restaurar : GlifoTitulo.Maximizar;
        maxBtn.Invalidate();
    }

    // ---------- Sobre e Opções ----------

    void AbrirSobre()
    {
        using var dlg = new SobreForm();
        dlg.ShowDialog(this);
    }

    void AbrirOpcoes()
    {
        using var dlg = new OpcoesForm(cfg);
        if (dlg.ShowDialog(this) != DialogResult.OK)
            return;

        var anterior = cfg;
        cfg = dlg.Resultado;
        AplicarConfig(anterior);
    }

    // Se uma coluna extra nova (ou com outro caminho) foi criada, é preciso ler os XMLs de novo
    static bool ExtrasMudaram(Config antes, Config depois)
    {
        var anterior = antes.Extras.ToDictionary(x => x.Id, x => x.Caminho + "|" + x.Numerica);
        foreach (var x in depois.Extras)
            if (!anterior.TryGetValue(x.Id, out var chave) || chave != x.Caminho + "|" + x.Numerica)
                return true;
        return false;
    }

    void AplicarConfig(Config anterior)
    {
        Cl.AplicarEsquema(cfg.EsquemaTitulo);
        Cl.DefinirFonte(cfg.TamanhoFonte);
        Font = Cl.Fonte;
        AplicarEstiloGrade();
        statusPainel.Visible = cfg.MostrarBarraStatus;
        AjustarColunasLista();

        if (temResultados)
        {
            if (ExtrasMudaram(anterior, cfg))
                ExecutarSoma(true);   // lê os XMLs de novo, mantendo as notas marcadas e desmarcadas
            else
                MontarTabela();
        }

        barraTitulo.Invalidate();
        pastasLb.Invalidate();
        detalhes.Invalidate();
        Invalidate(true);
        cfg.Salvar();
    }

    // ---------- Tabela: estilo e colunas ----------

    static void EstilizarGrade(DataGridView g)
    {
        g.Dock = DockStyle.Fill;
        g.AllowUserToAddRows = false;
        g.AllowUserToResizeRows = false;
        g.AllowUserToOrderColumns = true;   // arrastar os títulos reordena as colunas
        g.ReadOnly = true;
        g.MultiSelect = false;
        g.RowHeadersVisible = false;
        g.SelectionMode = DataGridViewSelectionMode.FullRowSelect;
        g.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill;
        g.BorderStyle = BorderStyle.None;
        g.BackgroundColor = Color.White;
        g.GridColor = Cl.Face;
        g.CellBorderStyle = DataGridViewCellBorderStyle.None;
        g.EnableHeadersVisualStyles = false;
        g.ColumnHeadersBorderStyle = DataGridViewHeaderBorderStyle.Raised; // cabeçalho com relevo 3D
        g.ColumnHeadersHeightSizeMode = DataGridViewColumnHeadersHeightSizeMode.DisableResizing;
        g.Visible = false;

        var cab = g.ColumnHeadersDefaultCellStyle;
        cab.BackColor = Cl.Face;
        cab.ForeColor = Color.Black;
        cab.SelectionBackColor = Cl.Face;
        cab.SelectionForeColor = Color.Black;
        cab.Alignment = DataGridViewContentAlignment.MiddleLeft;
        cab.Padding = new Padding(4, 0, 4, 0);

        var cel = g.DefaultCellStyle;
        cel.BackColor = Color.White;
        cel.ForeColor = Color.Black;
        cel.SelectionForeColor = Color.White;
        cel.Padding = new Padding(4, 0, 4, 0);

        // Menos cintilação ao desenhar células personalizadas
        typeof(DataGridView)
            .GetProperty("DoubleBuffered", BindingFlags.Instance | BindingFlags.NonPublic)?
            .SetValue(g, true);
    }

    // Parte do estilo que depende das Opções (fonte, altura, cor de seleção)
    void AplicarEstiloGrade()
    {
        detalhes.Font = Cl.Fonte;
        detalhes.ColumnHeadersDefaultCellStyle.Font = Cl.Fonte;
        detalhes.ColumnHeadersHeight = cfg.AlturaLinha + 2;
        detalhes.RowTemplate.Height = cfg.AlturaLinha;
        detalhes.DefaultCellStyle.SelectionBackColor = Cl.Selecao;
        pastasLb.ItemHeight = Math.Max(20, cfg.AlturaLinha);
    }

    void LimparTabela()
    {
        montandoColunas = true;
        try
        {
            detalhes.Rows.Clear();
            detalhes.Columns.Clear();
        }
        finally
        {
            montandoColunas = false;
        }
        grupos.Clear();
    }

    // Cria as colunas conforme as Opções (a primeira, "Pasta / nota", sempre existe e fica fixa)
    void MontarColunas()
    {
        montandoColunas = true;
        try
        {
            idsColunas.Clear();

            void Adicionar(string id, string titulo, float peso, DataGridViewContentAlignment? alinhamento = null, Color? cor = null)
            {
                int i = detalhes.Columns.Add(id, titulo);
                var coluna = detalhes.Columns[i];
                coluna.FillWeight = cfg.LarguraColunas.TryGetValue(id, out var salvo) && salvo > 0 ? salvo : peso;
                coluna.SortMode = DataGridViewColumnSortMode.Programmatic; // a ordenação é feita pelo programa (respeita os grupos)
                if (alinhamento is DataGridViewContentAlignment a)
                {
                    coluna.HeaderCell.Style.Alignment = a;
                    coluna.DefaultCellStyle.Alignment = a;
                }
                if (cor is Color c)
                    coluna.DefaultCellStyle.ForeColor = c;
                idsColunas.Add(id);
            }

            Adicionar("doc", "Pasta / nota", 260);
            if (cfg.ColNotas) Adicionar("notas", "Notas", 60, DataGridViewContentAlignment.MiddleCenter, Cl.Selecao);
            if (cfg.ColEmissao) Adicionar("emissao", "Emissão", 90);
            if (cfg.ColCliente) Adicionar("cliente", "Cliente destino", 240);
            if (cfg.ColCidade) Adicionar("cidade", "Cidade destino", 150);
            foreach (var extra in cfg.Extras.Where(x => x.Visivel))
                Adicionar("x:" + extra.Id, extra.Titulo, 120, extra.Numerica ? DataGridViewContentAlignment.MiddleRight : null);
            if (cfg.ColValor) Adicionar("total", "Valor (R$)", 110, DataGridViewContentAlignment.MiddleRight, Cl.Verde);

            detalhes.Columns["doc"]!.Frozen = true; // não deixa a primeira coluna sair do lugar

            // ordem escolhida (arrastando os títulos ou pelas Opções)
            int posicao = 1;
            foreach (var id in cfg.IdsEmOrdem())
                if (detalhes.Columns.Contains(id))
                    detalhes.Columns[id]!.DisplayIndex = posicao++;

            // seta de ordenação no título da coluna escolhida
            foreach (DataGridViewColumn coluna in detalhes.Columns)
                coluna.HeaderCell.SortGlyphDirection = SortOrder.None;
            if (ordenarPor != null && detalhes.Columns.Contains(ordenarPor))
                detalhes.Columns[ordenarPor]!.HeaderCell.SortGlyphDirection = crescente ? SortOrder.Ascending : SortOrder.Descending;
            else
                ordenarPor = null;
        }
        finally
        {
            montandoColunas = false;
        }
    }

    // Depois de arrastar a borda de uma coluna: guarda a largura (em pixels) de cada coluna e a usa como "peso".
    // (Sem isso, o DataGridView volta às larguras antigas na próxima vez que recalcula o layout.)
    // Só é chamado quando o usuário mexe numa coluna: guardar a cada remontagem faria as colunas crescerem aos poucos.
    void FixarLarguras()
    {
        if (detalhes.Columns.Count == 0 || !detalhes.Visible || detalhes.ClientSize.Width < 300)
            return;

        // primeiro lê todas as larguras; só depois muda os pesos (cada mudança recalcula o layout)
        var larguras = detalhes.Columns.Cast<DataGridViewColumn>()
            .Select(c => (Coluna: c, Largura: c.Width))
            .ToList();

        foreach (var item in larguras)
        {
            item.Coluna.FillWeight = Math.Max(1, item.Largura);
            cfg.LarguraColunas[item.Coluna.Name] = item.Largura;
        }
        pesosAlterados = true;
    }

    void SalvarPesosSeAlterados()
    {
        if (!pesosAlterados)
            return;
        pesosAlterados = false;
        cfg.Salvar();
    }

    // ----- linha-guia vertical ao arrastar a borda de uma coluna -----

    void TabelaMouseDown(object? sender, MouseEventArgs e)
    {
        if (e.Button != MouseButtons.Left)
            return;

        if (NaBordaDeColuna(e.Location))
        {
            guiaX = e.X;
            detalhes.Invalidate();
        }
    }

    // O ponto está sobre a borda direita de alguma coluna, na faixa dos títulos?
    bool NaBordaDeColuna(Point p)
    {
        if (detalhes.Columns.Count == 0 || p.Y < 0 || p.Y >= detalhes.ColumnHeadersHeight)
            return false;

        foreach (DataGridViewColumn coluna in detalhes.Columns)
        {
            if (!coluna.Visible)
                continue;
            var area = detalhes.GetColumnDisplayRectangle(coluna.Index, false);
            if (area.Width > 0 && Math.Abs(area.Right - p.X) <= 3)
                return true;
        }
        return false;
    }

    void TabelaMouseMoveGuia(object? sender, MouseEventArgs e)
    {
        if (guiaX < 0)
            return;

        int antigo = guiaX;
        guiaX = Math.Clamp(e.X, 0, detalhes.ClientSize.Width - 1);
        detalhes.Invalidate(new Rectangle(antigo - 2, 0, 5, detalhes.Height));
        detalhes.Invalidate(new Rectangle(guiaX - 2, 0, 5, detalhes.Height));
    }

    void TabelaMouseUp(object? sender, MouseEventArgs e)
    {
        if (guiaX >= 0)
        {
            guiaX = -1;
            detalhes.Invalidate();
            FixarLarguras();
        }
        SalvarPesosSeAlterados();
    }

    void TabelaPaint(object? sender, PaintEventArgs e)
    {
        if (guiaX < 0)
            return;
        using var caneta = new Pen(Color.FromArgb(64, 64, 64), 2);
        e.Graphics.DrawLine(caneta, guiaX, 0, guiaX, detalhes.ClientSize.Height);
    }

    // Tira o destaque azul da tabela (nenhuma linha fica selecionada sem o usuário pedir)
    void LimparSelecao()
    {
        detalhes.ClearSelection();
        detalhes.CurrentCell = null;
    }

    // O usuário arrastou um título de coluna: guarda a nova ordem
    void ColunaReordenada(object? sender, DataGridViewColumnEventArgs e)
    {
        if (montandoColunas || !temResultados)
            return;

        var todos = cfg.IdsEmOrdem();
        var visiveis = detalhes.Columns.Cast<DataGridViewColumn>()
            .Where(c => c.Name != "doc")
            .OrderBy(c => c.DisplayIndex)
            .Select(c => c.Name)
            .ToList();

        // as colunas ocultas continuam onde estavam; só as visíveis trocam de lugar entre si
        var fila = new Queue<string>(visiveis);
        var novo = new List<string>();
        foreach (var id in todos)
            novo.Add(detalhes.Columns.Contains(id) && fila.Count > 0 ? fila.Dequeue() : id);

        cfg.OrdemColunas = novo;
        cfg.Salvar();
    }

    // Clique no título de uma coluna: 1º crescente, 2º decrescente, 3º volta à ordem original
    void ColunaClicada(object? sender, DataGridViewCellMouseEventArgs e)
    {
        if (e.Button != MouseButtons.Left || !temResultados)
            return;

        var id = detalhes.Columns[e.ColumnIndex].Name;
        if (ordenarPor == id)
        {
            if (crescente)
                crescente = false;
            else
                ordenarPor = null;
        }
        else
        {
            ordenarPor = id;
            crescente = true;
        }
        MontarTabela();
    }

    // ---------- Tabela: conteúdo ----------

    string TextoData(NotaXml n) =>
        n.Data?.ToString(cfg.FormatoData, CultureInfo.InvariantCulture) ?? n.EmissaoTexto;

    string TextoColuna(string id, NotaXml n)
    {
        switch (id)
        {
            case "doc": return "NF " + n.Numero;
            case "emissao": return TextoData(n);
            case "cliente": return n.Cliente;
            case "cidade": return n.Cidade;
            case "total": return n.Total.ToString("N2", PtBr);
            default:
                return id.StartsWith("x:") && n.Extras.TryGetValue(id[2..], out var valor) ? valor : "";
        }
    }

    object[] LinhaDeNota(NotaXml nota) => idsColunas.Select(id => (object)TextoColuna(id, nota)).ToArray();

    object[] LinhaDeGrupo(string nome, string notas) =>
        idsColunas.Select(id => (object)(id == "doc" ? nome : id == "notas" ? notas : "")).ToArray();

    static DataGridViewRow NovaLinha(DataGridView grade, object[] valores)
    {
        var linha = new DataGridViewRow();
        linha.CreateCells(grade, valores);
        return linha;
    }

    void EstilizarCabecalhoGrupo(DataGridViewRow cab, int faixa, bool concluida)
    {
        // Linhas de pasta alternam entre dois tons de cinza (se a opção estiver ligada)
        cab.Height = cfg.AlturaLinha + 2;
        cab.DefaultCellStyle.BackColor = cfg.LinhasAlternadas && faixa % 2 == 1 ? Cl.FaixaB : Cl.FaixaA;
        cab.DefaultCellStyle.Font = FonteDoGrupo(concluida);
        // pasta concluída: tudo cinza e riscado (vazio = cor normal da coluna)
        cab.DefaultCellStyle.ForeColor = concluida ? Cl.Desabilitado : Color.Empty;
    }

    Font FonteDoGrupo(bool concluida)
    {
        if (concluida)
            return cfg.PastasEmNegrito ? Cl.FonteNegritoRiscada : Cl.FonteRiscada;
        return cfg.PastasEmNegrito ? Cl.FonteNegrito : Cl.Fonte;
    }

    // ----- ordenação -----

    static int CompararTexto(string a, string b) =>
        string.Compare(a, b, PtBr, CompareOptions.IgnoreCase);

    static int CompararNumeroOuTexto(string a, string b) =>
        long.TryParse(a, out var na) && long.TryParse(b, out var nb) ? na.CompareTo(nb) : CompararTexto(a, b);

    int CompararNotas(NotaXml a, NotaXml b)
    {
        switch (ordenarPor)
        {
            case "doc": return CompararNumeroOuTexto(a.Numero, b.Numero);
            case "emissao": return Comparer<DateTime?>.Default.Compare(a.Data, b.Data);
            case "cliente": return CompararTexto(a.Cliente, b.Cliente);
            case "cidade": return CompararTexto(a.Cidade, b.Cidade);
            case "total": return a.Total.CompareTo(b.Total);
            default:
                if (ordenarPor != null && ordenarPor.StartsWith("x:"))
                {
                    var id = ordenarPor[2..];
                    a.Extras.TryGetValue(id, out var va);
                    b.Extras.TryGetValue(id, out var vb);
                    var coluna = cfg.Extras.FirstOrDefault(c => c.Id == id);
                    if (coluna?.Numerica == true &&
                        decimal.TryParse(va, NumberStyles.Number, PtBr, out var da) &&
                        decimal.TryParse(vb, NumberStyles.Number, PtBr, out var db))
                        return da.CompareTo(db);
                    return CompararTexto(va ?? "", vb ?? "");
                }
                return 0;
        }
    }

    // As notas de cada pasta são ordenadas pela coluna escolhida
    IEnumerable<NotaXml> OrdenarNotas(List<NotaXml> notas)
    {
        if (ordenarPor == null || ordenarPor == "notas")
            return notas;
        var comparador = Comparer<NotaXml>.Create(CompararNotas);
        return crescente ? notas.OrderBy(n => n, comparador) : notas.OrderByDescending(n => n, comparador);
    }

    string NomeDoGrupo(PastaResultado p) => p.Avulsos ? "XMLs avulsos" : NomeCurto(p.Pasta);

    // As pastas são ordenadas quando a coluna escolhida faz sentido para elas (nome, notas ou valor)
    IEnumerable<PastaResultado> OrdenarGrupos(List<PastaResultado> lista)
    {
        if (ordenarPor != "doc" && ordenarPor != "notas" && ordenarPor != "total")
            return lista;

        Func<PastaResultado, IComparable> chave = ordenarPor switch
        {
            "doc" => p => NomeDoGrupo(p),
            "notas" => p => p.Notas.Count(n => n.Marcada),
            _ => p => p.Notas.Where(n => n.Marcada).Sum(n => n.Total)
        };
        return crescente ? lista.OrderBy(chave) : lista.OrderByDescending(chave);
    }

    // Monta a tabela a partir dos dados já lidos (sem ler os XMLs de novo)
    void MontarTabela()
    {
        // lembra quais pastas estavam abertas
        var abertas = abertasSalvas ?? new Dictionary<string, bool>(StringComparer.OrdinalIgnoreCase);
        abertasSalvas = null;
        foreach (var g in grupos)
            abertas[g.Pasta] = g.Aberto;

        LimparTabela();
        MontarColunas();

        // As linhas são montadas fora da tabela e adicionadas de uma vez (bem mais rápido)
        var linhas = new List<DataGridViewRow>();
        int faixa = 0;

        foreach (var pr in OrdenarGrupos(resultado))
        {
            var chave = pr.Avulsos ? ChaveAvulsos : pr.Pasta;
            var nomeGrupo = NomeDoGrupo(pr);
            bool concluida = cfg.EstaConcluida(chave);

            if (!pr.Existe)
            {
                var aviso = NovaLinha(detalhes, LinhaDeGrupo(nomeGrupo, "-"));
                aviso.Tag = new GrupoDetalhe { Nome = nomeGrupo + "  (não encontrado)", Pasta = chave, Avulsos = pr.Avulsos, Existe = false, Aberto = false, Concluida = concluida };
                EstilizarCabecalhoGrupo(aviso, faixa++, concluida);
                linhas.Add(aviso);
                continue;
            }

            bool aberto = abertas.TryGetValue(chave, out var anterior) ? anterior : !cfg.PastasRecolhidas;
            var grupo = new GrupoDetalhe
            {
                Nome = nomeGrupo,
                Pasta = chave,
                Avulsos = pr.Avulsos,
                Aberto = aberto,
                Concluida = concluida,
                Movida = !pr.Avulsos && cfg.OrigemMovida(pr.Pasta).Length > 0
            };
            var cab = NovaLinha(detalhes, LinhaDeGrupo(nomeGrupo, ""));
            cab.Tag = grupo;
            EstilizarCabecalhoGrupo(cab, faixa++, concluida);
            cab.Cells[0].ToolTipText = pr.Avulsos ? "Arquivos XML adicionados um a um" : pr.Pasta; // passe o mouse para ver o caminho completo
            grupo.Cabecalho = cab;
            grupos.Add(grupo);
            linhas.Add(cab);

            // Uma linha por nota (arquivo)
            foreach (var nota in OrdenarNotas(pr.Notas))
            {
                var linha = NovaLinha(detalhes, LinhaDeNota(nota));
                linha.Tag = nota;
                linha.Height = cfg.AlturaLinha;
                linha.Cells[0].ToolTipText = nota.Arquivo;
                linha.Visible = aberto;
                grupo.Linhas.Add(linha);
                linhas.Add(linha);
            }
        }

        detalhes.Rows.AddRange(linhas.ToArray());
        Recalcular();
        LimparSelecao(); // ao remontar, o DataGridView seleciona a 1ª linha sozinho: desfaz isso
    }

    // Quadradinho [+] / [-] da árvore, como no Explorer antigo
    static void DesenharCaixaArvore(Graphics g, Point p, bool aberto)
    {
        using var contorno = new Pen(Cl.Sombra);
        using var traco = new Pen(Color.Black);
        g.FillRectangle(Brushes.White, p.X, p.Y, 9, 9);
        g.DrawRectangle(contorno, p.X, p.Y, 8, 8);
        g.DrawLine(traco, p.X + 2, p.Y + 4, p.X + 6, p.Y + 4);
        if (!aberto)
            g.DrawLine(traco, p.X + 4, p.Y + 2, p.X + 4, p.Y + 6);
    }

    // Primeira coluna.
    // Pasta: [concluída] [+/-] ícone nome     Nota: [incluir na soma] ícone nome
    void DesenharColunaNome(object? sender, DataGridViewCellPaintingEventArgs e)
    {
        if (e.RowIndex < 0 || e.ColumnIndex != 0)
            return;
        if (e.Graphics is not Graphics g)
            return;

        var linha = detalhes.Rows[e.RowIndex];
        if (linha.Tag is not GrupoDetalhe && linha.Tag is not NotaXml)
            return;

        bool selecionada = (e.State & DataGridViewElementStates.Selected) != 0;
        e.PaintBackground(e.ClipBounds, selecionada);

        var r = e.CellBounds;
        int cy = r.Y + r.Height / 2;
        int x = r.X + 4;
        string texto;
        Font fonte;
        Color cor;

        if (linha.Tag is GrupoDetalhe grupo)
        {
            // [concluída] [mover] [+/-] [ícone] nome
            CheckBoxRenderer.DrawCheckBox(g, new Point(r.X + GrupoCaixaX, cy - 6),
                grupo.Concluida
                    ? System.Windows.Forms.VisualStyles.CheckBoxState.CheckedNormal
                    : System.Windows.Forms.VisualStyles.CheckBoxState.UncheckedNormal);
            if (grupo.PodeMover)
                DesenharBotaoMover(g, new Rectangle(r.X + BotaoMoverX, cy - 8, BotaoMoverLargura, 16), grupo.Movida);
            DesenharCaixaArvore(g, new Point(r.X + 46, cy - 4), grupo.Aberto);
            Icones.Desenhar(g, grupo.Avulsos ? Icones.Documento : Icones.Pasta, r.X + 62, cy - 8);
            x = r.X + 82;
            texto = grupo.Nome;
            fonte = FonteDoGrupo(grupo.Concluida);
            cor = selecionada ? Color.White : (grupo.Concluida ? Cl.Desabilitado : Color.Black);
        }
        else
        {
            var nota = (NotaXml)linha.Tag!;
            x = r.X + CaixaX;
            CheckBoxRenderer.DrawCheckBox(g, new Point(x, cy - 6),
                nota.Marcada
                    ? System.Windows.Forms.VisualStyles.CheckBoxState.CheckedNormal
                    : System.Windows.Forms.VisualStyles.CheckBoxState.UncheckedNormal);
            Icones.Desenhar(g, Icones.Documento, x + 19, cy - 8);
            x += 39;
            texto = "NF " + nota.Numero;
            fonte = detalhes.Font;
            cor = selecionada ? Color.White : (nota.Marcada ? Color.Black : Cl.Desabilitado);
        }

        TextRenderer.DrawText(g, texto, fonte,
            new Rectangle(x, r.Y, Math.Max(10, r.Right - x - 2), r.Height), cor, FlagsEsq);
        e.Handled = true;
    }

    // ----- cliques na tabela -----

    bool ClicouNaCaixa(DataGridViewRow linha, int x) => linha.Tag switch
    {
        GrupoDetalhe => x >= GrupoCaixaX - 2 && x <= GrupoCaixaX + 16,
        NotaXml => x >= CaixaX - 3 && x <= CaixaX + 16,
        _ => false
    };

    static bool ClicouNoBotaoMover(int x) => x >= BotaoMoverX && x <= BotaoMoverX + BotaoMoverLargura;

    void AlternarCaixa(DataGridViewRow linha)
    {
        if (linha.Tag is NotaXml nota)
        {
            nota.Marcada = !nota.Marcada;
            Recalcular();
        }
        else if (linha.Tag is GrupoDetalhe grupo)
        {
            AlternarConcluida(grupo);
        }
    }

    // Clique: caixa (nota inclusa na soma / pasta concluída) ou, na linha da pasta, recolher e expandir
    void DetalhesMouseClick(object? sender, DataGridViewCellMouseEventArgs e)
    {
        if (e.RowIndex < 0 || e.Button != MouseButtons.Left)
            return;
        var linha = detalhes.Rows[e.RowIndex];

        if (e.ColumnIndex == 0 && ClicouNaCaixa(linha, e.X))
        {
            AlternarCaixa(linha);
            LimparSelecao();
            return;
        }

        // botão de mover (ao lado da caixa da pasta)
        if (e.ColumnIndex == 0 && linha.Tag is GrupoDetalhe movivel && movivel.PodeMover && ClicouNoBotaoMover(e.X))
        {
            MoverOuDevolver(movivel);
            LimparSelecao();
            return;
        }

        if (linha.Tag is GrupoDetalhe grupo)
        {
            detalhes.CurrentCell = null; // não dá para esconder a linha que está selecionada
            AplicarGrupo(linha, grupo, !grupo.Aberto);
        }
    }

    // O segundo clique de um clique duplo também vale como clique na caixa
    void DetalhesDuploClique(object? sender, DataGridViewCellMouseEventArgs e)
    {
        if (e.RowIndex < 0 || e.ColumnIndex != 0 || e.Button != MouseButtons.Left)
            return;
        var linha = detalhes.Rows[e.RowIndex];
        if (ClicouNaCaixa(linha, e.X))
        {
            AlternarCaixa(linha);
            LimparSelecao();
        }
    }

    void AplicarGrupo(DataGridViewRow cabecalho, GrupoDetalhe grupo, bool aberto)
    {
        grupo.Aberto = aberto;
        foreach (var linha in grupo.Linhas)
            linha.Visible = aberto;
        detalhes.InvalidateRow(cabecalho.Index);
    }

    // ---------- Pasta concluída (e mover para outra pasta) ----------

    void Aviso(string texto) =>
        MessageBox.Show(texto, Text, MessageBoxButtons.OK, MessageBoxIcon.Warning);

    // Caixa da pasta: só marca ou desmarca como concluída (riscada e cinza). Não move nada.
    void AlternarConcluida(GrupoDetalhe grupo)
    {
        string chave = grupo.Avulsos ? ChaveAvulsos : grupo.Pasta;
        cfg.DefinirConcluida(chave, !grupo.Concluida);
        cfg.Salvar();
        MontarTabela();
    }

    // Botão ao lado da caixa: move a pasta para a pasta de destino; se ela já foi movida, devolve ao local de origem
    void MoverOuDevolver(GrupoDetalhe grupo)
    {
        if (!grupo.PodeMover)
            return;

        string atual = grupo.Pasta;
        string origem = cfg.OrigemMovida(atual);

        if (origem.Length > 0)
        {
            // já foi movida: devolve
            if (Directory.Exists(origem))
            {
                Aviso("Não foi possível devolver a pasta: já existe uma pasta em\n" + origem);
                return;
            }

            try
            {
                MoverDiretorio(atual, origem);
                AtualizarCaminhoPasta(atual, origem);
                cfg.RenomearCaminho(atual, origem);
                cfg.RemoverMovida(origem);
                campoStatus.Text = $"Pasta \"{grupo.Nome}\" devolvida ao local de origem.";
            }
            catch (Exception ex)
            {
                Aviso("Não foi possível devolver a pasta:\n" + ex.Message);
                return;
            }
        }
        else
        {
            // ainda no lugar original: move para a pasta de destino
            var destino = cfg.PastaDestinoConcluidas;
            if (destino.Length == 0 || !Directory.Exists(destino))
            {
                Aviso("Escolha primeiro a pasta de destino em Opções > Comportamento > Mover pastas.");
                return;
            }

            var novo = Path.Combine(destino, NomeCurto(atual));
            var dentroDela = atual.TrimEnd('\\', '/') + Path.DirectorySeparatorChar;
            if (Directory.Exists(novo))
            {
                Aviso("Já existe uma pasta com esse nome no destino:\n" + novo);
                return;
            }
            if (novo.StartsWith(dentroDela, StringComparison.OrdinalIgnoreCase))
            {
                Aviso("A pasta de destino fica dentro da própria pasta que seria movida.");
                return;
            }

            try
            {
                MoverDiretorio(atual, novo);
                AtualizarCaminhoPasta(atual, novo);
                cfg.RenomearCaminho(atual, novo);
                cfg.MarcarMovida(novo, atual);
                campoStatus.Text = $"Pasta \"{grupo.Nome}\" movida para {destino}.";
            }
            catch (Exception ex)
            {
                Aviso("Não foi possível mover a pasta:\n" + ex.Message);
                return;
            }
        }

        cfg.Salvar();
        MontarTabela();
    }

    // Botãozinho 3D com uma seta: para a direita = mover; para a esquerda (apertado) = devolver
    static void DesenharBotaoMover(Graphics g, Rectangle r, bool devolver)
    {
        using var face = new SolidBrush(Cl.Face);
        using var seta = new SolidBrush(Color.FromArgb(0, 0, 128));
        g.FillRectangle(face, r);
        if (devolver)
            Bevel.Pressionado(g, r);
        else
            Bevel.Elevado(g, r);

        int d = devolver ? 1 : 0;
        int cx = r.X + r.Width / 2 + d;
        int cy = r.Y + r.Height / 2 + d;
        if (!devolver)
        {
            g.FillRectangle(seta, cx - 6, cy - 1, 7, 2);
            g.FillPolygon(seta, new[] { new Point(cx, cy - 4), new Point(cx + 5, cy), new Point(cx, cy + 4) });
        }
        else
        {
            g.FillRectangle(seta, cx - 1, cy - 1, 7, 2);
            g.FillPolygon(seta, new[] { new Point(cx, cy - 4), new Point(cx - 5, cy), new Point(cx, cy + 4) });
        }
    }

    // Dicas da tabela: os botões explicam o que fazem; o resto mostra o caminho completo
    void TabelaMouseMove(object? sender, DataGridViewCellMouseEventArgs e)
    {
        string texto = "";
        if (e.RowIndex >= 0 && e.ColumnIndex >= 0)
        {
            var linha = detalhes.Rows[e.RowIndex];
            if (e.ColumnIndex == 0 && linha.Tag is GrupoDetalhe grupo && ClicouNaCaixa(linha, e.X))
                texto = grupo.Concluida ? "Desmarcar como concluída" : "Marcar a pasta como concluída";
            else if (e.ColumnIndex == 0 && linha.Tag is GrupoDetalhe movivel && movivel.PodeMover && ClicouNoBotaoMover(e.X))
                texto = movivel.Movida ? "Devolver a pasta ao local de origem" : "Mover a pasta para a pasta de destino";
            else
                texto = linha.Cells[e.ColumnIndex].ToolTipText;
        }

        if (texto == dicaTabelaTexto)
            return;
        dicaTabelaTexto = texto;
        dicaTabela.SetToolTip(detalhes, texto);
    }

    void LimparDicaTabela()
    {
        dicaTabelaTexto = "";
        dicaTabela.SetToolTip(detalhes, "");
    }

    // Move uma pasta inteira. Entre discos diferentes, copia tudo e só então apaga a origem.
    static void MoverDiretorio(string origem, string destino)
    {
        var pai = Path.GetDirectoryName(destino);
        if (!string.IsNullOrEmpty(pai))
            Directory.CreateDirectory(pai);

        try
        {
            Directory.Move(origem, destino);
            return;
        }
        catch (IOException) when (!string.Equals(Path.GetPathRoot(origem), Path.GetPathRoot(destino), StringComparison.OrdinalIgnoreCase))
        {
            // outro disco: segue para a cópia
        }

        try
        {
            CopiarDiretorio(origem, destino);
        }
        catch
        {
            try { Directory.Delete(destino, true); } catch { /* limpeza de uma cópia incompleta */ }
            throw;
        }
        Directory.Delete(origem, true);
    }

    static void CopiarDiretorio(string origem, string destino)
    {
        Directory.CreateDirectory(destino);
        foreach (var arquivo in Directory.GetFiles(origem))
            File.Copy(arquivo, Path.Combine(destino, Path.GetFileName(arquivo)));
        foreach (var sub in Directory.GetDirectories(origem))
            CopiarDiretorio(sub, Path.Combine(destino, Path.GetFileName(sub)));
    }

    // Depois de mover uma pasta, atualiza a lista, os resultados e os caminhos das notas
    void AtualizarCaminhoPasta(string antigo, string novo)
    {
        string Trocar(string caminho)
        {
            if (string.Equals(caminho, antigo, StringComparison.OrdinalIgnoreCase))
                return novo;
            var prefixo = antigo.TrimEnd('\\', '/') + Path.DirectorySeparatorChar;
            return caminho.StartsWith(prefixo, StringComparison.OrdinalIgnoreCase)
                ? novo.TrimEnd('\\', '/') + Path.DirectorySeparatorChar + caminho[prefixo.Length..]
                : caminho;
        }

        for (int i = 0; i < pastasLb.Items.Count; i++)
        {
            var atual = (string)pastasLb.Items[i];
            var trocado = Trocar(atual);
            if (trocado != atual)
                pastasLb.Items[i] = trocado;
        }

        foreach (var pr in resultado)
            if (!pr.Avulsos)
                pr.Pasta = Trocar(pr.Pasta);

        foreach (var g in grupos)
            if (!g.Avulsos)
                g.Pasta = Trocar(g.Pasta);

        foreach (var nota in todasNotas)
            nota.Arquivo = Trocar(nota.Arquivo);

        AtualizarPastas();
    }

    // ---------- Totais ----------

    // Atualiza contagens, totais e cores conforme as notas marcadas
    void Recalcular()
    {
        int iNotas = detalhes.Columns.Contains("notas") ? detalhes.Columns["notas"]!.Index : -1;
        int iTotal = detalhes.Columns.Contains("total") ? detalhes.Columns["total"]!.Index : -1;

        foreach (var grupo in grupos)
        {
            int marcadas = 0;
            decimal soma = 0;

            foreach (var linha in grupo.Linhas)
            {
                var nota = (NotaXml)linha.Tag!;
                linha.DefaultCellStyle.ForeColor = nota.Marcada ? Color.Empty : Cl.Desabilitado; // vazio = cor normal da coluna
                if (nota.Marcada)
                {
                    marcadas++;
                    soma += nota.Total;
                }
            }

            if (grupo.Cabecalho != null)
            {
                if (iNotas >= 0) grupo.Cabecalho.Cells[iNotas].Value = marcadas.ToString(PtBr);
                if (iTotal >= 0) grupo.Cabecalho.Cells[iTotal].Value = soma.ToString("N2", PtBr);
            }
        }

        // Total geral: cada nota (arquivo) conta uma vez, mesmo se aparecer em duas pastas.
        // Pastas concluídas continuam entrando na soma.
        var marcadasGeral = todasNotas.Where(n => n.Marcada).ToList();
        campoNotas.Text = "Notas somadas: " + marcadasGeral.Count.ToString(PtBr);
        campoTotal.Text = "Total geral: R$ " + marcadasGeral.Sum(n => n.Total).ToString("N2", PtBr);

        detalhes.Invalidate();
    }

    void MostrarResultados()
    {
        detalhes.Visible = temResultados;
        vazioLbl.Visible = !temResultados;
        if (!temResultados)
        {
            campoNotas.Text = "Notas somadas: –";
            campoTotal.Text = "Total geral: –";
        }
    }

    // ---------- Lista de pastas e arquivos ----------

    // Um item que termina em .xml é um arquivo avulso; qualquer outro é uma pasta
    static bool EhArquivo(string caminho) => caminho.EndsWith(".xml", StringComparison.OrdinalIgnoreCase);

    void DesenharPasta(object? sender, DrawItemEventArgs e)
    {
        if (e.Index < 0 || e.Index >= pastasLb.Items.Count)
            return;

        var caminho = (string)pastasLb.Items[e.Index];
        bool selecionada = (e.State & DrawItemState.Selected) != 0;
        var g = e.Graphics;
        var area = e.Bounds;

        using (var fundo = new SolidBrush(selecionada ? Cl.Selecao : pastasLb.BackColor))
            g.FillRectangle(fundo, area);

        Icones.Desenhar(g, EhArquivo(caminho) ? Icones.Documento : Icones.Pasta, area.X + 3, area.Y + (area.Height - 16) / 2);
        TextRenderer.DrawText(g, NomeCurto(caminho), pastasLb.Font,
            new Rectangle(area.X + 24, area.Y, Math.Max(10, area.Width - 26), area.Height),
            selecionada ? Color.White : Color.Black, FlagsEsq);

        if ((e.State & DrawItemState.Focus) != 0)
            e.DrawFocusRectangle();
    }

    // Dica amarela com o caminho completo do item sob o mouse
    void ListaMouseMove(object? sender, MouseEventArgs e)
    {
        int i = pastasLb.IndexFromPoint(e.Location);
        if (i >= 0 && !pastasLb.GetItemRectangle(i).Contains(e.Location))
            i = -1;
        if (i == dicaIndice)
            return;

        dicaIndice = i;
        dicaCaminho.SetToolTip(pastasLb, i >= 0 ? (string)pastasLb.Items[i] : "");
    }

    // Mostra a lista de pastas e arquivos em 1, 2 ou 3 colunas (Opções > Aparência)
    void AjustarColunasLista()
    {
        int n = Math.Clamp(cfg.ColunasPastas, 1, 3);
        pastasLb.MultiColumn = n > 1;
        if (n > 1)
            pastasLb.ColumnWidth = Math.Max(90, (pastasLb.ClientSize.Width - 4) / n);
        pastasLb.Invalidate();
    }

    void AtualizarPastas()
    {
        int n = pastasLb.Items.Count;
        grupoPastas.Text = n == 0 ? "Pastas e arquivos" : $"Pastas e arquivos ({n})";
        vazioPastasLbl.Visible = n == 0;
        removerBtn.Enabled = n > 0;
        limparBtn.Enabled = n > 0;
        dicaIndice = -2;
    }

    void AdicionarPastas(object? sender, EventArgs e)
    {
        // Seletor do Explorador com seleção múltipla (Ctrl / Shift)
        var dlg = new Microsoft.Win32.OpenFolderDialog
        {
            Title = "Escolha uma ou mais pastas com os XMLs",
            Multiselect = true
        };

        if (ultimaPasta != null && Directory.Exists(ultimaPasta))
            dlg.InitialDirectory = ultimaPasta;

        if (dlg.ShowDialog() != true)
            return;

        foreach (var pasta in dlg.FolderNames)
            AdicionarNaLista(pasta);
    }

    // Escolher arquivos XML avulsos (não precisa ser uma pasta inteira)
    void AdicionarXmls(object? sender, EventArgs e)
    {
        var dlg = new Microsoft.Win32.OpenFileDialog
        {
            Title = "Escolha um ou mais arquivos XML",
            Filter = "Arquivos XML (*.xml)|*.xml|Todos os arquivos (*.*)|*.*",
            Multiselect = true
        };

        if (ultimaPasta != null && Directory.Exists(ultimaPasta))
            dlg.InitialDirectory = ultimaPasta;

        if (dlg.ShowDialog() != true)
            return;

        int ignorados = 0;
        foreach (var arquivo in dlg.FileNames)
        {
            if (EhArquivo(arquivo))
                AdicionarNaLista(arquivo);
            else
                ignorados++;
        }

        if (ignorados > 0)
            Aviso($"{ignorados} arquivo(s) foram ignorados: só arquivos com a extensão .xml podem ser adicionados.");
    }

    void AdicionarNaLista(string caminho)
    {
        // Guarda a pasta onde o item está, para a próxima janela abrir ao lado dele
        ultimaPasta = EhArquivo(caminho)
            ? Path.GetDirectoryName(caminho)
            : Path.GetDirectoryName(caminho.TrimEnd('\\', '/')) ?? caminho;

        bool jaExiste = pastasLb.Items.Cast<string>()
            .Any(p => string.Equals(p, caminho, StringComparison.OrdinalIgnoreCase));
        if (!jaExiste)
            pastasLb.Items.Add(caminho);
        AtualizarPastas();
    }

    void RemoverSelecionadas()
    {
        foreach (var item in pastasLb.SelectedItems.Cast<object>().ToList())
            pastasLb.Items.Remove(item);
        AtualizarPastas();
    }

    // ---------- Arrastar pastas e XMLs do Explorador ----------

    void HabilitarArrastar(Control c)
    {
        c.AllowDrop = true;
        c.DragEnter += ArrastarEntrar;
        c.DragLeave += ArrastarSair;
        c.DragDrop += ArrastarSoltar;
    }

    void ArrastarEntrar(object? sender, DragEventArgs e)
    {
        bool arquivos = e.Data?.GetDataPresent(DataFormats.FileDrop) == true;
        e.Effect = arquivos ? DragDropEffects.Copy : DragDropEffects.None;
        DestacarZonaDeSoltar(arquivos);
    }

    void ArrastarSair(object? sender, EventArgs e) => DestacarZonaDeSoltar(false);

    void ArrastarSoltar(object? sender, DragEventArgs e)
    {
        DestacarZonaDeSoltar(false);
        if (e.Data?.GetData(DataFormats.FileDrop) is not string[] caminhos)
            return;

        foreach (var caminho in caminhos)
            if (Directory.Exists(caminho) || (File.Exists(caminho) && EhArquivo(caminho))) // ignora outros tipos de arquivo
                AdicionarNaLista(caminho);
    }

    // A lista fica amarelada enquanto você arrasta algo por cima
    void DestacarZonaDeSoltar(bool ativo)
    {
        var cor = ativo ? Cl.Dica : Color.White;
        if (pastasLb.BackColor == cor)
            return;
        pastasLb.BackColor = cor;
        vazioPastasLbl.BackColor = cor;
        pastasLb.Invalidate();
    }

    // ---------- Soma ----------

    // "preservar": relê os XMLs mas mantém quais notas estavam marcadas ou desmarcadas
    void ExecutarSoma(bool preservar)
    {
        Dictionary<string, bool>? marcacao = preservar
            ? todasNotas.ToDictionary(n => n.Arquivo, n => n.Marcada, StringComparer.OrdinalIgnoreCase)
            : null;

        if (preservar)
        {
            abertasSalvas = new Dictionary<string, bool>(StringComparer.OrdinalIgnoreCase);
            foreach (var g in grupos)
                abertasSalvas[g.Pasta] = g.Aberto;
        }

        LimparTabela();
        resultado = new List<PastaResultado>();
        todasNotas = new List<NotaXml>();
        temResultados = false;
        MostrarResultados();

        var itens = pastasLb.Items.Cast<string>().ToList();
        if (itens.Count == 0)
        {
            MessageBox.Show("Adicione pelo menos uma pasta ou arquivo XML para somar.", Text, MessageBoxButtons.OK, MessageBoxIcon.Information);
            return;
        }

        var erros = new List<string>();
        var opcoes = new EnumerationOptions { RecurseSubdirectories = cfg.IncluirSubpastas, IgnoreInaccessible = true };

        // Cada XML é lido uma única vez, mesmo que apareça em mais de uma pasta selecionada
        var cache = new Dictionary<string, NotaXml?>(StringComparer.OrdinalIgnoreCase);

        NotaXml? Obter(string arquivo, bool avulso)
        {
            if (!cache.TryGetValue(arquivo, out var nota))
            {
                nota = LerNota(arquivo, erros, cfg);
                if (nota == null && avulso)
                    erros.Add($"{Path.GetFileName(arquivo)}: não parece ser uma NF-e (número da nota não encontrado).");
                if (nota != null && marcacao != null && marcacao.TryGetValue(arquivo, out var marcada))
                    nota.Marcada = marcada;
                cache[arquivo] = nota;
            }
            return nota;
        }

        PastaResultado? avulsos = null; // todos os XMLs avulsos formam um único grupo

        foreach (var item in itens)
        {
            if (EhArquivo(item))
            {
                if (avulsos == null)
                {
                    avulsos = new PastaResultado { Pasta = ChaveAvulsos, Avulsos = true, Existe = true };
                    resultado.Add(avulsos);
                }

                if (!File.Exists(item))
                {
                    erros.Add($"Arquivo não encontrado: {item}");
                    continue;
                }

                var avulsa = Obter(item, true);
                if (avulsa != null && !avulsos.Notas.Contains(avulsa))
                    avulsos.Notas.Add(avulsa);
                continue;
            }

            var pr = new PastaResultado { Pasta = item, Existe = Directory.Exists(item) };
            resultado.Add(pr);

            if (!pr.Existe)
            {
                erros.Add($"Pasta não encontrada: {item}");
                continue;
            }

            foreach (var arquivo in Directory.EnumerateFiles(item, "*.xml", opcoes))
            {
                var nota = Obter(arquivo, false);
                if (nota != null)
                    pr.Notas.Add(nota);
            }
        }

        // Cada nota (arquivo) conta uma vez no total geral, mesmo se uma pasta estiver dentro de outra
        todasNotas = cache.Values.Where(n => n != null).Cast<NotaXml>().ToList();

        temResultados = true;
        MostrarResultados();
        MontarTabela();
        campoStatus.Text = TemPastaDentroDeOutra(itens.Where(i => !EhArquivo(i)).ToList())
            ? "Há pastas dentro de outras: no total geral, cada nota é contada uma vez."
            : "Clique em uma pasta para ver as notas e desmarque as que não devem entrar na soma.";

        if (erros.Count > 0)
            MessageBox.Show(
                $"{erros.Count} problema(s) encontrado(s):\n\n" + string.Join("\n", erros.Take(15)),
                Text, MessageBoxButtons.OK, MessageBoxIcon.Warning);
    }

    // Devolve null se o arquivo não for uma NF-e ou não puder ser lido
    static NotaXml? LerNota(string arquivo, List<string> erros, Config cfg)
    {
        try
        {
            var doc = XDocument.Load(arquivo);

            // Dados de identificação da nota ficam dentro de <ide>
            var ide = doc.Descendants().FirstOrDefault(x => x.Name.LocalName == "ide");
            var numero = LerTexto(ide, "nNF");
            if (numero.Length == 0)
                return null;

            var emissaoTexto = LerTexto(ide, "dhEmi");
            if (emissaoTexto.Length == 0)
                emissaoTexto = LerTexto(ide, "dEmi"); // NF-e versão 2.00
            DateTime? data = null;
            if (emissaoTexto.Length >= 10 &&
                DateTime.TryParseExact(emissaoTexto[..10], "yyyy-MM-dd", CultureInfo.InvariantCulture, DateTimeStyles.None, out var dia))
                data = dia;

            // Destinatário e emitente da nota
            var cliente = LeitorXml.LerCaminho(doc, "dest/xNome");
            var cidade = LeitorXml.LerCaminho(doc, "dest/enderDest/xMun");
            var emitCnpj = LeitorXml.LerCaminho(doc, "emit/CNPJ");
            var emitNome = LeitorXml.LerCaminho(doc, "emit/xNome");
            var emitFantasia = LeitorXml.LerCaminho(doc, "emit/xFant");

            // Colunas extras escolhidas nas Opções
            var extras = new Dictionary<string, string>();
            foreach (var coluna in cfg.Extras)
            {
                var bruto = LeitorXml.LerCaminho(doc, coluna.Caminho);
                if (coluna.Numerica && decimal.TryParse(bruto, NumberStyles.Number, CultureInfo.InvariantCulture, out var numero2))
                    bruto = numero2.ToString("N2", PtBr);
                extras[coluna.Id] = bruto;
            }

            // Uma nota pode ter mais de uma forma de pagamento (várias <vPag>)
            var valores = doc.Descendants()
                .Where(x => x.Name.LocalName == "vPag")
                .Select(x => decimal.Parse(x.Value.Trim(), NumberStyles.Number, CultureInfo.InvariantCulture))
                .ToList();

            // A nota começa desmarcada se for de R$ 0,00 ou de um emitente diferente do filtro (conforme as Opções)
            bool zerada = cfg.ZeradasDesmarcadas && valores.Sum() == 0m;
            bool outroEmissor = cfg.FiltrarEmissor && !FiltroEmissor.Confere(cfg.EmissorFiltro, emitCnpj, emitNome, emitFantasia);

            return new NotaXml
            {
                Arquivo = arquivo,
                Numero = numero,
                Data = data,
                EmissaoTexto = emissaoTexto,
                Cliente = cliente,
                Cidade = cidade,
                EmitCnpj = emitCnpj,
                EmitNome = emitNome,
                EmitFantasia = emitFantasia,
                Extras = extras,
                Valores = valores,
                Marcada = !zerada && !outroEmissor
            };
        }
        catch (Exception ex)
        {
            erros.Add($"{Path.GetFileName(arquivo)}: {ex.Message}");
            return null;
        }
    }

    static bool TemPastaDentroDeOutra(List<string> pastas)
    {
        foreach (var a in pastas)
            foreach (var b in pastas)
            {
                if (ReferenceEquals(a, b)) continue;
                var baseA = a.TrimEnd('\\', '/') + Path.DirectorySeparatorChar;
                if (b.StartsWith(baseA, StringComparison.OrdinalIgnoreCase))
                    return true;
            }
        return false;
    }

    static string NomeCurto(string pasta)
    {
        var nome = Path.GetFileName(pasta.TrimEnd('\\', '/'));
        return string.IsNullOrEmpty(nome) ? pasta : nome;
    }

    static string LerTexto(XElement? pai, string nome) =>
        pai?.Elements().FirstOrDefault(x => x.Name.LocalName == nome)?.Value.Trim() ?? "";
}
