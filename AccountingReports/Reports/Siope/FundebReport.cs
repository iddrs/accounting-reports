using Npgsql;
using QuestPDF.Fluent;
using QuestPDF.Helpers;
using QuestPDF.Infrastructure;
using System.Data;

namespace AccountingReports.Reports.Siope
{
    internal class FundebReport : IReport
    {
        private NpgsqlConnection _conn;

        private string _title = "Relatório do Fundeb 70%/30% - SIOPE";

        private string _remessa;

        private Document? _document = null;
        public FundebReport(NpgsqlConnection conn)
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

                                    header.Cell().Row(1).Column(1).Element(HeaderStyle).Text("Fonte de recursos");
                                    header.Cell().Row(1).Column(2).Element(HeaderStyle).AlignRight().Text("70%");
                                    header.Cell().Row(1).Column(3).Element(HeaderStyle).AlignRight().Text("30%");
                                    header.Cell().Row(1).Column(4).Element(HeaderStyle).AlignRight().Text("Total");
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

            string data_inicial = $"{remessa.Substring(0, 4)}-01-01";
            string data_final = $"{remessa.Substring(0, 4)}-{remessa.Substring(4, 2)}-{DateTime.DaysInMonth(int.Parse(remessa.Substring(0, 4)), int.Parse(remessa.Substring(4, 2)))}";

            string sql =    $@"
WITH t1 AS (
SELECT
'Fundeb' AS fr,
CASE
	WHEN (codigo_acompanhamento_orcamentario = 1070) THEN valor_liquidacao
	ELSE 0::money
END AS remuneracao,
CASE
	WHEN (codigo_acompanhamento_orcamentario <> 1070) THEN valor_liquidacao
	ELSE 0::money
END AS outros
FROM PAD.liquidacao
WHERE remessa = {remessa}
AND fonte_recurso = 540
AND data_liquidacao BETWEEN '{data_inicial}' AND '{data_final}'
AND rubrica LIKE '31%'
),
t2 AS (
SELECT
fr,
remuneracao,
outros,
(remuneracao + outros) AS total
FROM t1
)
SELECT
fr,
SUM(remuneracao)::DECIMAL AS remuneracao,
SUM(outros)::DECIMAL AS outros,
SUM(total)::DECIMAL AS total
FROM t2
GROUP BY fr
            ";

            DataTable dt = new DataTable();
            dt.Columns.Add("fonte_recurso", typeof(string));
            dt.Columns.Add("remuneracao", typeof(decimal));
            dt.Columns.Add("outros", typeof(decimal));
            dt.Columns.Add("total", typeof(decimal));

            using(NpgsqlCommand cmd = new(sql, _conn))
            using(NpgsqlDataReader reader = cmd.ExecuteReader())
            {
                while(reader.Read())
                {
                    DataRow row = dt.NewRow();
                    row["fonte_recurso"] = reader.GetString(0);
                    row["remuneracao"] = reader.GetDecimal(1);
                    row["outros"] = reader.GetDecimal(2);
                    row["total"] = reader.GetDecimal(3);
                    dt.Rows.Add(row);
                }
            }
            BuilPdf(dt);
        }
    }
}
