using Npgsql;
using QuestPDF.Fluent;
using QuestPDF.Helpers;
using QuestPDF.Infrastructure;
using System.Data;

namespace AccountingReports.Reports.Siope
{
    internal class RendimentosReport : IReport
    {
        private NpgsqlConnection _conn;

        private string _title = "Relatório de rendimentos - SIOPE";

        private string _remessa;

        private Document? _document = null;
        public RendimentosReport(NpgsqlConnection conn)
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
                                    header.Cell().Row(1).Column(2).Element(HeaderStyle).AlignRight().Text("Arrecadado");
                                    header.Cell().Row(1).Column(3).Element(HeaderStyle).AlignRight().Text("Previsão atualizada");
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
SELECT
CASE
	WHEN (fonte_recurso IN (500, 501) AND codigo_acompanhamento_orcamentario = 1001) THEN 'Recursos próprios'
	WHEN fonte_recurso = 540 THEN 'Fundeb de impostos'
	WHEN fonte_recurso = 541 THEN 'Fundeb VAAF'
	WHEN fonte_recurso = 542 THEN 'Fundeb VAAT'
	WHEN fonte_recurso = 543 THEN 'Fundeb VAAR'
	WHEN fonte_recurso = 550 THEN 'Salário-educação'
	WHEN fonte_recurso = 551 THEN 'PDDE'
	WHEN fonte_recurso = 552 THEN 'PNAE'
	WHEN fonte_recurso = 553 THEN 'PNATE'
	WHEN fonte_recurso = 569 THEN 'Outras transferências do FNDE'
	WHEN fonte_recurso IN (570, 571, 572, 575) THEN 'Convênios destinados à Educação'
	WHEN fonte_recurso = 573 THEN 'Royalties do petróleo e gás natural'
	WHEN fonte_recurso = 574 THEN 'Operações de crédito'
	WHEN fonte_recurso = 599 THEN 'Outros recursos vinculados à Educação'
	ELSE 'N'
END AS fr,
receita_realizada,
previsao_atualizada
FROM PAD.bal_rec
WHERE remessa = {remessa}
AND tipo_nivel_receita LIKE 'A'
AND natureza_receita LIKE '1321%'
)

SELECT
fr,
SUM(receita_realizada)::DECIMAL AS arrecadado,
SUM(previsao_atualizada)::DECIMAL AS previsao_atualizada
FROM t1
WHERE fr NOT LIKE 'N'
GROUP BY fr
UNION ALL
SELECT
'Total',
SUM(receita_realizada)::DECIMAL AS arrecadado,
SUM(previsao_atualizada)::DECIMAL AS previsao_atualizada
FROM t1
WHERE fr NOT LIKE 'N'
                            ";

            DataTable dt = new DataTable();
            dt.Columns.Add("fonte_recurso", typeof(string));
            dt.Columns.Add("arrecadado", typeof(decimal));
            dt.Columns.Add("previsao_atualizada", typeof(decimal));

            using(NpgsqlCommand cmd = new(sql, _conn))
            using(NpgsqlDataReader reader = cmd.ExecuteReader())
            {
                while(reader.Read())
                {
                    DataRow row = dt.NewRow();
                    row["fonte_recurso"] = reader.GetString(0);
                    row["arrecadado"] = reader.GetDecimal(1);
                    row["previsao_atualizada"] = reader.GetDecimal(2);
                    dt.Rows.Add(row);
                }
            }
            BuilPdf(dt);
        }
    }
}
