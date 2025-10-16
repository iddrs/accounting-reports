using Npgsql;
using QuestPDF.Fluent;
using QuestPDF.Helpers;
using QuestPDF.Infrastructure;
using System.Data;

namespace AccountingReports.Reports.Siope
{
    internal class RestosPagarReport : IReport
    {
        private NpgsqlConnection _conn;

        private string _title = "Relatório de Restos a Pagar - SIOPE";

        private string _remessa;

        private Document? _document = null;
        public RestosPagarReport(NpgsqlConnection conn)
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

                                    header.Cell().Row(1).Column(1).Element(HeaderStyle).Text("Fonte de recurso");
                                    header.Cell().Row(1).Column(2).Element(HeaderStyle).AlignRight().Text("Saldo inicial");
                                    header.Cell().Row(1).Column(3).Element(HeaderStyle).AlignRight().Text("Cancelado");
                                    header.Cell().Row(1).Column(4).Element(HeaderStyle).AlignRight().Text("Liquidado");
                                    header.Cell().Row(1).Column(5).Element(HeaderStyle).AlignRight().Text("Pago");
                                    header.Cell().Row(1).Column(6).Element(HeaderStyle).AlignRight().Text("Saldo final");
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
	WHEN (fonte_recurso IN (500, 502) AND codigo_acompanhamento_orcamentario = 1001) THEN 'Recursos próprios'
	WHEN fonte_recurso = 540 THEN 'Fundeb de impostos'
	WHEN fonte_recurso IN (541, 542) THEN 'Fundeb VAAF + VAAT'
	WHEN fonte_recurso = 550 THEN 'Salário=educação'
	ELSE 'N'
END AS fr,
rp_saldo_inicial,
rp_cancelado,
rp_liquidado,
rp_pago,
rp_saldo_final
FROM PAD.restos_pagar
WHERE remessa = {remessa}
AND funcao = 12
)

SELECT
fr,
SUM(rp_saldo_inicial)::DECIMAL AS saldo_inicial,
SUM(rp_cancelado)::DECIMAL AS cancelado,
SUM(rp_liquidado)::DECIMAL AS liquidado,
SUM(rp_pago)::DECIMAL AS pago,
SUM(rp_saldo_final)::DECIMAL AS saldo_final
FROM t1
WHERE fr NOT LIKE 'N'
GROUP BY fr
UNION ALL
SELECT
'Total',
SUM(rp_saldo_inicial)::DECIMAL AS saldo_inicial,
SUM(rp_cancelado)::DECIMAL AS cancelado,
SUM(rp_liquidado)::DECIMAL AS liquidado,
SUM(rp_pago)::DECIMAL AS pago,
SUM(rp_saldo_final)::DECIMAL AS saldo_final
FROM t1
WHERE fr NOT LIKE 'N'
                            ";

            DataTable dt = new DataTable();
            dt.Columns.Add("fr", typeof(string));
            dt.Columns.Add("saldo_inicial", typeof(decimal));
            dt.Columns.Add("cancelado", typeof(decimal));
            dt.Columns.Add("liquidado", typeof(decimal));
            dt.Columns.Add("pago", typeof(decimal));
            dt.Columns.Add("saldo_final", typeof(decimal));

            using(NpgsqlCommand cmd = new(sql, _conn))
            using(NpgsqlDataReader reader = cmd.ExecuteReader())
            {
                while(reader.Read())
                {
                    DataRow row = dt.NewRow();
                    row["fr"] = reader.GetString(0);
                    row["saldo_inicial"] = reader.GetDecimal(1);
                    row["cancelado"] = reader.GetDecimal(2);
                    row["liquidado"] = reader.GetDecimal(3);
                    row["pago"] = reader.GetDecimal(4);
                    row["saldo_final"] = reader.GetDecimal(5);
                    dt.Rows.Add(row);
                }
            }
            BuilPdf(dt);
        }
    }
}
