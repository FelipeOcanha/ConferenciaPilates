using ConferenciaPilates;
using ConferenciaPilates.Classes;
using ConferenciaPilates.Relatorio;
using OfficeOpenXml;
using PdfSharpCore.Fonts;

public class Program
{

    private readonly static string[] MesAno = ["Janeiro", "Fevereiro", "Março", "Abril", "Maio", "Junho", "Julho", "Agosto", "Setembro", "Outubro", "Novembro", "Dezembro"];
    private readonly static int coluna_nome = 2;
    private readonly static int coluna_valorMensalidade = 8;
    private readonly static int coluna_tipoPagamento = 11;
    private readonly static int coluna_valorMaquina = 12;
    private readonly static int coluna_valorPagamentoProfessor = 13;


    private readonly static int coluna_valorMensalidade_GymPass = 4;
    private readonly static int coluna_valorPagamentoProfessor_GymPass = 5;

    public static void Main(string[] args)
    {
        try
        {
            Console.WriteLine("============================================= ***** =============================================");
            Console.WriteLine("Antes de iniciar, certifique-se que os nomes das abas estão em letra mínuscula");
            Console.WriteLine("============================================= ***** =============================================");
            Console.WriteLine("Digite o diretorio e o nome do arquivo sem extensão (D:\\meuComputador\\arquivo\\teste):");
            string nomeArquivo = Console.ReadLine();
            nomeArquivo += ".xlsx";

            int mesAtual = DateTime.Now.Month;
            string nomeMesPassado = MesAno[mesAtual - 2];

            // Se o mes passado for Janeiro, o retrasado deve ser dezembro, para isso é preciso tratar o índice
            string nomeMesRetrasado = MesAno[mesAtual - 3 > 0 ? mesAtual - 2 : 11 /*Dezembro*/];

            List<Aluno> aluno_mes_passado = new List<Aluno>();
            List<Aluno> aluno_mes_retrasado = new List<Aluno>();

            LerDadosPlanilha(nomeArquivo, nomeMesPassado, ref aluno_mes_passado);
            LerDadosPlanilha(nomeArquivo, nomeMesRetrasado, ref aluno_mes_retrasado);

            RelatorioPagamento.Gerar(aluno_mes_passado, aluno_mes_retrasado);
        }
        catch (Exception ex)
        {

            Console.WriteLine($"Foi identificado um erro durante o processo: {ex.Message}");
            Console.WriteLine($"Cerifique-se que o arquivo fornecido contem o diretório, e que foi utilizado o nome correto");
        }
    }

    private static void LerDadosPlanilha(string nomeArquivo, string aba, ref List<Aluno> alunos)
    {
        ExcelPackage.License.SetNonCommercialPersonal("Jennifer");
        using (var package = new ExcelPackage(new FileInfo(nomeArquivo)))
        {
            var worksheet = package.Workbook.Worksheets[aba.ToLowerInvariant()]; // Primeira planilha

            int totalLinhas = worksheet.Dimension.Rows;

            Dictionary<string, Aluno> dicionarioAlunos = new Dictionary<string, Aluno>();
            bool tratar_Parte_Convenio_GymPass_E_TotalPass = false;

            for (int row = 5; row <= totalLinhas; row++) //As 4 primeiras linhas são descartaveis
            {
                //O padrão muda quando é GymPass, então precisamos tratar isso
                if (!tratar_Parte_Convenio_GymPass_E_TotalPass) // Depois que muda 1 vez, não precisamos mais validar
                    tratar_Parte_Convenio_GymPass_E_TotalPass = worksheet.Cells[row, coluna_nome].Text == "Total";

                //Todas as linhas importantes, começam na primeira coluna com um número, as demais não, e estas podemos ignorar
                if (worksheet.Cells[row, 1].Text == "" || worksheet.Cells[row, 1].Text == "QT")
                    continue;

                if (!tratar_Parte_Convenio_GymPass_E_TotalPass)
                {
                    decimal mensalidade = 0;
                    decimal taxaMaquina = 0;
                    decimal valorPagoProfessor = 0;

                    decimal.TryParse(worksheet.Cells[row, coluna_valorMensalidade].Text, out mensalidade);
                    decimal.TryParse(worksheet.Cells[row, coluna_valorMaquina].Text, out taxaMaquina);
                    decimal.TryParse(worksheet.Cells[row, coluna_valorPagamentoProfessor].Text, out valorPagoProfessor);

                    alunos.Add(new Aluno()
                    {
                        nome = worksheet.Cells[row, coluna_nome].Text,
                        valorMensalidade = mensalidade,
                        taxaMaquina = taxaMaquina,
                        valorPagoProfessor = valorPagoProfessor,
                        tipoPagamento = ConverterTipoPagamento(worksheet.Cells[row, coluna_tipoPagamento].Text)
                    });
                }
                else
                {
                    decimal mensalidade = 0;
                    decimal valorPagoProfessor = 0;

                    decimal.TryParse(worksheet.Cells[row, coluna_valorMensalidade_GymPass].Text, out mensalidade);
                    decimal.TryParse(worksheet.Cells[row, coluna_valorPagamentoProfessor_GymPass].Text, out valorPagoProfessor);

                    string nome = worksheet.Cells[row, coluna_nome].Text;
                    bool aula_experimental = mensalidade == 0;

                    if (dicionarioAlunos.ContainsKey(nome))
                    {
                        dicionarioAlunos[nome].valorMensalidade += mensalidade;
                        dicionarioAlunos[nome].valorPagoProfessor += valorPagoProfessor;
                        dicionarioAlunos[nome].frequencia_gympass ++;
                        
                    }
                    else
                    {
                        dicionarioAlunos.Add(nome, new Aluno()
                        {
                            nome = nome,
                            valorMensalidade = mensalidade,
                            valorPagoProfessor = valorPagoProfessor,
                            frequencia_gympass = 1,
                            tipoPagamento = TipoPagamento.GymPass_TotalPass
                        });
                    }
                }
            }

            if(dicionarioAlunos != null && dicionarioAlunos.Count > 0)
                alunos.AddRange(dicionarioAlunos.Values);
        }
    }

    private static TipoPagamento ConverterTipoPagamento(string tipoPagamento)
    {
        return tipoPagamento.ToLower() switch
        {
            "cartãocrédito" or "cartao credito" or "cartão crédito" or "cartao crédito" or "crédito" or "credito" => TipoPagamento.CartaoCredito,
            "cartãodebito" or "cartao debito" or "cartão débito" or "cartao débito" or "débito" or "debito" => TipoPagamento.CartaoDebito,
            "pix" => TipoPagamento.Pix,
            "dinheiro" => TipoPagamento.Dinheiro,
            "boleto" => TipoPagamento.Boleto,
            _ => TipoPagamento.NaoPagou
        };
    }
}
