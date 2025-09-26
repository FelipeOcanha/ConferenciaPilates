namespace ConferenciaPilates.Classes
{
    public class Aluno
    {
        public string nome { get; set; } = String.Empty;
        public decimal valorMensalidade { get; set; }
        public decimal valorDivisao
        {
            get
            {
                return valorMensalidade / 2;
            }
        }
        public TipoPagamento tipoPagamento { get; set; }
        public decimal taxaMaquina { get; set; } = 0;
        public decimal percentualDescontoTaxa
        {
            get
            {
                return 100 - (taxaMaquina * 100)/valorMensalidade;
            }
        }

        public bool experimental { get; set; } = false;
        public decimal valorPagoProfessor { get; set; } = 0;
        public int frequencia_gympass { get; set; } = 0;
    }
}
