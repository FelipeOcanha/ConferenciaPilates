using ConferenciaPilates.Classes;

namespace ConferenciaPilates.Relatorio
{
    public static class RelatorioPagamento
    {
        public static void Gerar(List<Aluno> listaAlunosMesPassado, List<Aluno> listaAlunosMesRetrasado)
        {
            // Filtra alunos cujo TipoPagamento não seja GymPass_TotalPass
            var filtro = TipoPagamento.GymPass_TotalPass;

            var alunosMesPassadoFiltrados = listaAlunosMesPassado
                .Where(a => a.tipoPagamento != filtro)
                .ToList();

            var alunosMesRetrasadoFiltrados = listaAlunosMesRetrasado
                .Where(a => a.tipoPagamento != filtro)
                .ToList();

            #region Descobrir alunos que entraram e saíram
            // Alunos presentes no mês passado mas não no mês retrasado
            var lista_novos_alunos = alunosMesPassadoFiltrados
                .Where(a => !alunosMesRetrasadoFiltrados.Any(b => b.nome == a.nome))
                .ToList();

            // Alunos presentes no mês retrasado mas não no mês passado
            var lista_alunos_sairam = alunosMesRetrasadoFiltrados
                .Where(a => !alunosMesPassadoFiltrados.Any(b => b.nome == a.nome))
                .ToList();
            #endregion Descobrir alunos que entraram e saíram

            #region Descobrir alunos com valor divergente
            // Alunos presentes nas duas listas, mas com valor pago diferente
            var alunosComValorDivergente = alunosMesPassadoFiltrados
                .Join(
                    alunosMesRetrasadoFiltrados,
                    a => a.nome,
                    b => b.nome,
                    (a, b) => new AlunoComparacao { AlunoMesPassado = a, AlunoMesRetrasado = b }
                )
                .Where(x => x.AlunoMesPassado.valorDivisao != x.AlunoMesRetrasado.valorPagoProfessor)
                .ToList();

            #endregion Descobrir alunos com valor divergente
            var baseDir = AppDomain.CurrentDomain.BaseDirectory;
            var raizProjeto = Directory.GetParent(baseDir).Parent.Parent.Parent.FullName; // Sobe 3 níveis
            var dir = Path.Combine(raizProjeto, "Relatorio", "Salario");

            ExibirRelatorioPDF(lista_alunos_sairam, lista_novos_alunos, alunosComValorDivergente, alunosMesPassadoFiltrados, dir);
        }

        public static void ExibirRelatorioPDF(
            List<Aluno> alunosSairam,
            List<Aluno> alunosNovos,
            List<AlunoComparacao> alunosComValorDivergente,
            List<Aluno> alunosGymPassTotalPass,
            string caminhoArquivo)
        {
        }
    }
}
