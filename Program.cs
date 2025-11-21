using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using AppExcel.Models;
using ClosedXML.Excel;

namespace AppExcel
{
    internal class Program
    {
        static void Main(string[] args)
        {
            List<Pessoa> listaPessoa = new List<Pessoa>();
            var pasta = new XLWorkbook("C:\\Users\\Vitor\\Desktop\\other\\arquivos\\arquivo.xlsx");

            var plan = pasta.Worksheet(1); //Selecionei a planilha 1

            int qtdLinhas = plan.RowsUsed().Count(); //Quantas linhas estão sendo usadas

            string opc = "S";

            int linhaLivre = qtdLinhas + 1;

            while(opc.ToUpper() != "N")
            {
                plan.Cell(linhaLivre, 1).Value = linhaLivre-1;
                Console.Write("Nome.......: ");
                plan.Cell(linhaLivre, 2).Value = Console.ReadLine();
                Console.Write("CPF........: ");
                plan.Cell(linhaLivre, 3).Value = Console.ReadLine();
                Console.Write("Salário....: ");
                plan.Cell(linhaLivre, 4).Value = Console.ReadLine();

                //Salvar na planilha
                pasta.Save();
                qtdLinhas = plan.RowsUsed().Count(); //Quantas linhas estão sendo usadas
                linhaLivre = qtdLinhas + 1;

                Console.WriteLine("\n" +
                    "Deseja continuar? S/N :");
                opc = Console.ReadLine();
                Console.Clear();
            }

            for(int i = 2; i < qtdLinhas+1; i++)
            {
                Pessoa pessoa = new Pessoa();
                pessoa.Id = Convert.ToInt32(plan.Cell(i,1).Value.ToString());
                pessoa.Nome = plan.Cell(i, 2).Value.ToString();
                pessoa.Cpf = plan.Cell(i, 3).Value.ToString();
                pessoa.Salario = Convert.ToDecimal(plan.Cell(i, 4).Value.ToString());
                listaPessoa.Add(pessoa);
            }

            foreach(var item in listaPessoa)
            {
                Console.WriteLine($"Nome: {item.Nome}");
            }
        }
    }
}
