using Npgsql;
using QuestPDF.Fluent;
using QuestPDF.Helpers;
using QuestPDF.Infrastructure;
using System.Data;

namespace AccountingReports.Reports.Siops
{
    internal class BalRecReport : IReport
    {
        private NpgsqlConnection _conn;

        private string _title = "Relatório de Balanço da Receita - SIOPS";

        private string _remessa;

        private Document? _document = null;
        public BalRecReport(NpgsqlConnection conn)
        {
            _conn = conn;
        }

        public void Open()
        {
            _document?.GeneratePdfAndShow();
        }

        private void BuilPdf(DataTable dt)
        {
            _document = Document.Create(document => {
                document.Page(page =>
                {
                    page.Size(PageSizes.A4);
                    //page.Size(PageSizes.A4.Landscape());
                    
                    page.Margin(15, Unit.Millimetre);
                    page.PageColor(Colors.White);
                    page.DefaultTextStyle(x => x.FontSize(10).FontFamily(Fonts.Calibri));

                    page.Header()
                    .BorderBottom(1).BorderColor(Colors.Grey.Lighten1)
                    .PaddingBottom(1)
                    .Row(row =>
                    {
                        int ano = int.Parse(_remessa.Substring(0, 4));
                        int mes = int.Parse(_remessa.Substring(4, 2));
                        DateTime competencia = new(ano, mes, 1);
                        row.RelativeItem().Column(column =>
                        {
                            column.Item().AlignLeft().Text(_title).FontSize(14).Bold();
                        });
                        row.RelativeItem().Column(column =>
                        {
                            column.Item().AlignRight().Text($"Competência {competencia.ToString("MMMM 'de' yyyy")}").SemiBold();
                        });
                    });

                    page.Footer()
                    .BorderTop(1).BorderColor(Colors.Grey.Lighten1)
                    .PaddingTop(1)
                    .Row(row =>
                    {
                        row.RelativeItem().Column(column =>
                        {
                            column.Item().AlignLeft().Text($"Gerado em {DateTime.Now.ToString("dd/MM/yyyy 'às' HH:mm:ss")}");
                        });
                        row.RelativeItem().Column(column =>
                        {
                            column.Item().AlignRight().Text(x =>
                            {
                                x.Span("pág. ");
                                x.CurrentPageNumber();
                                x.Span(" / ");
                                x.TotalPages();
                            });
                        });
                    });

                    page.Content()
                        .Column(x =>
                        {
                            x.Item().Table(table => {

                                table.ColumnsDefinition(columns =>
                                {
                                    columns.ConstantColumn(100);
                                    columns.RelativeColumn();
                                    columns.RelativeColumn();
                                    columns.RelativeColumn();
                                    columns.RelativeColumn();
                                    columns.RelativeColumn();
                                    columns.RelativeColumn();
                                });

                                static IContainer HeaderStyle(IContainer container)
                                {
                                    return container
                                    .BorderBottom(1).BorderColor(Colors.Black)
                                    .PaddingBottom(5).PaddingTop(5)
                                    .DefaultTextStyle(x => x.Bold());
                                }
                                table.Header(header =>
                                {

                                    header.Cell().Row(1).Column(1).Element(HeaderStyle).Text("Receita");
                                    header.Cell().Row(1).Column(2).Element(HeaderStyle).AlignRight().Text("Previsão inicial");
                                    header.Cell().Row(1).Column(3).Element(HeaderStyle).AlignRight().Text("Previsão atualizada");
                                    header.Cell().Row(1).Column(4).Element(HeaderStyle).AlignRight().Text("Arrecadado bruto");
                                    header.Cell().Row(1).Column(5).Element(HeaderStyle).AlignRight().Text("Dedução para o Fundeb");
                                    header.Cell().Row(1).Column(6).Element(HeaderStyle).AlignRight().Text("Outras deduções");
                                    header.Cell().Row(1).Column(7).Element(HeaderStyle).AlignRight().Text("Arrecadado líquido");
                                });

                                static IContainer CellStyle(IContainer container)
                                {
                                    return container
                                    .BorderTop(1).BorderColor(Colors.Grey.Lighten1)
                                    .BorderBottom(1).BorderColor(Colors.Grey.Lighten1);
                                }

                                static IContainer TotalStyle(IContainer container)
                                {
                                    return container
                                    .BorderTop(1).BorderColor(Colors.Grey.Lighten1)
                                    .BorderBottom(1).BorderColor(Colors.Black)
                                    .DefaultTextStyle(x => x.Bold());
                                }

                                uint r = 1;
                                foreach(DataRow row in dt.Rows)
                                {
                                    Func<IContainer, IContainer> style = row[0].ToString() == "Total" ? TotalStyle : CellStyle;

                                    table.Cell().Row(r).Column(1).Element(style).Text(row[0].ToString());
                                    table.Cell().Row(r).Column(2).Element(style).AlignRight().Text(decimal.Parse(row[1].ToString()).ToString("N2"));
                                    table.Cell().Row(r).Column(3).Element(style).AlignRight().Text(decimal.Parse(row[2].ToString()).ToString("N2"));
                                    table.Cell().Row(r).Column(4).Element(style).AlignRight().Text(decimal.Parse(row[3].ToString()).ToString("N2"));
                                    table.Cell().Row(r).Column(5).Element(style).AlignRight().Text(decimal.Parse(row[4].ToString()).ToString("N2"));
                                    table.Cell().Row(r).Column(6).Element(style).AlignRight().Text(decimal.Parse(row[5].ToString()).ToString("N2"));
                                    table.Cell().Row(r).Column(7).Element(style).AlignRight().Text(decimal.Parse(row[6].ToString()).ToString("N2"));
                                    r++;
                                }
                            });
                        });

                });
            })
                .WithMetadata(new DocumentMetadata
                {
                    Title = _title,
                    Author = "Everton da Rosa",
                    Subject = _title,
                    Creator = "Accounting Reports",
                    Language = "pt-BR",
                    CreationDate = DateTime.Now,
                    ModifiedDate = DateTime.Now
                })
                .WithSettings(new DocumentSettings
                {
                    PdfA = false,
                    CompressDocument = true
                });
        }

        public void Generate(string remessa)
        {
            _remessa = remessa;

            string sql =    $@"
WITH t1 AS (
SELECT DISTINCT
natureza_receita,
tipo_nivel_receita
FROM PAD.bal_rec
WHERE remessa = {remessa}
ORDER BY natureza_receita ASC
),

t2 AS (
SELECT
t1.natureza_receita,
t1.tipo_nivel_receita,
COALESCE(
(SELECT
SUM(receita_orcada)::DECIMAL
FROM PAD.bal_rec t
WHERE remessa = {remessa}
AND t.natureza_receita = t1.natureza_receita
AND t.categoria_receita NOT LIKE 'dedutora'), 0.0) AS previsao_inicial,
COALESCE(
(SELECT
SUM(previsao_atualizada)::DECIMAL
FROM PAD.bal_rec t
WHERE remessa = {remessa}
AND t.natureza_receita = t1.natureza_receita
AND t.categoria_receita NOT LIKE 'dedutora'), 0.0) AS previsao_atualizada,
COALESCE(
(SELECT
SUM(receita_realizada)::DECIMAL
FROM PAD.bal_rec t
WHERE remessa = {remessa}
AND t.natureza_receita = t1.natureza_receita
AND t.categoria_receita NOT LIKE 'dedutora'), 0.0) AS arrecadado_bruto,
COALESCE(
(SELECT
SUM(receita_realizada)::DECIMAL
FROM PAD.bal_rec t
WHERE remessa = {remessa}
AND t.natureza_receita = t1.natureza_receita
AND caracteristica_peculiar_receita = 105
), 0)::DECIMAL AS deducao_fundeb,
COALESCE(
(SELECT
SUM(receita_realizada)::DECIMAL
FROM PAD.bal_rec t
WHERE remessa = {remessa}
AND t.natureza_receita = t1.natureza_receita
AND caracteristica_peculiar_receita <> 105
AND categoria_receita LIKE 'deducao'
), 0)::DECIMAL AS outras_deducoes,
COALESCE(
(SELECT
SUM(receita_realizada)::DECIMAL
FROM PAD.bal_rec t
WHERE remessa = {remessa}
AND t.natureza_receita = t1.natureza_receita
), 0)::DECIMAL AS arrecadado_liquido
FROM t1
)

SELECT
CONCAT(
SUBSTRING(natureza_receita FROM 1 FOR 1), '.',
SUBSTRING(natureza_receita FROM 2 FOR 1), '.',
SUBSTRING(natureza_receita FROM 3 FOR 1), '.',
SUBSTRING(natureza_receita FROM 4 FOR 1), '.',
SUBSTRING(natureza_receita FROM 5 FOR 2), '.',
SUBSTRING(natureza_receita FROM 7 FOR 1), '.',
SUBSTRING(natureza_receita FROM 8 FOR 1), '.',
SUBSTRING(natureza_receita FROM 9 FOR 2), '.',
SUBSTRING(natureza_receita FROM 10 FOR 2), '.',
SUBSTRING(natureza_receita FROM 11 FOR 2)
) AS natureza_receita,
previsao_inicial,
previsao_atualizada,
arrecadado_bruto,
deducao_fundeb,
outras_deducoes,
arrecadado_liquido
FROM t2
UNION ALL
SELECT
'Total' AS natureza_receita,
SUM(previsao_inicial) AS previsao_inicial,
SUM(previsao_atualizada) AS previsao_atualizada,
SUM(arrecadado_bruto) AS arrecadado_bruto,
SUM(deducao_fundeb) AS deducao_fundeb,
SUM(outras_deducoes) AS outras_deducoes,
SUM(arrecadado_liquido) AS arrecadado_liquido
FROM t2
WHERE tipo_nivel_receita LIKE 'A';
                            ";

            DataTable dt = new DataTable();
            dt.Columns.Add("natureza_receita", typeof(string));
            dt.Columns.Add("previsao_inicial", typeof(decimal));
            dt.Columns.Add("previsao_atualizada", typeof(decimal));
            dt.Columns.Add("arrecadado_bruto", typeof(decimal));
            dt.Columns.Add("deducao_fundeb", typeof(decimal));
            dt.Columns.Add("outras_deducoes", typeof(decimal));
            dt.Columns.Add("arrecadado_liquido", typeof(decimal));

            using(NpgsqlCommand cmd = new(sql, _conn))
            using(NpgsqlDataReader reader = cmd.ExecuteReader())
            {
                while(reader.Read())
                {
                    DataRow row = dt.NewRow();
                    row["natureza_receita"] = reader.GetString(0);
                    row["previsao_inicial"] = reader.GetDecimal(1);
                    row["previsao_atualizada"] = reader.GetDecimal(2);
                    row["arrecadado_bruto"] = reader.GetDecimal(3);
                    row["deducao_fundeb"] = reader.GetDecimal(4);
                    row["outras_deducoes"] = reader.GetDecimal(5);
                    row["arrecadado_liquido"] = reader.GetDecimal(6);
                    dt.Rows.Add(row);
                }
            }
            BuilPdf(dt);
        }
    }
}
