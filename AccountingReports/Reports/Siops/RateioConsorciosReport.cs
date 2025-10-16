using Npgsql;
using QuestPDF.Fluent;
using QuestPDF.Helpers;
using QuestPDF.Infrastructure;
using System.Data;

namespace AccountingReports.Reports.Siops;

internal class RateioConsorciosReport : IReport
{
    private NpgsqlConnection _conn;

    private string _title = "Relatório de valores trasnferidos aos consórcios - SIOPS";

    private string _remessa;

    private Document? _document = null;
    public RateioConsorciosReport(NpgsqlConnection conn)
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

                                header.Cell().Row(1).Column(1).Element(HeaderStyle).Text("Consórcio");
                                header.Cell().Row(1).Column(2).Element(HeaderStyle).AlignCenter().Text("FR");
                                header.Cell().Row(1).Column(3).Element(HeaderStyle).AlignCenter().Text("CO");
                                header.Cell().Row(1).Column(4).Element(HeaderStyle).AlignCenter().Text("Subfunção");
                                header.Cell().Row(1).Column(5).Element(HeaderStyle).Text("Rubrica");
                                header.Cell().Row(1).Column(6).Element(HeaderStyle).AlignRight().Text("Valor transferido");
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
                                table.Cell().Row(r).Column(1).Element(CellStyle).Text(row[0].ToString());
                                table.Cell().Row(r).Column(2).Element(CellStyle).AlignCenter().Text(row[1].ToString());
                                table.Cell().Row(r).Column(3).Element(CellStyle).AlignCenter().Text(row[2].ToString());
                                table.Cell().Row(r).Column(4).Element(CellStyle).AlignCenter().Text(row[3].ToString());
                                table.Cell().Row(r).Column(5).Element(CellStyle).Text(row[4].ToString());
                                table.Cell().Row(r).Column(6).Element(CellStyle).AlignRight().Text(decimal.Parse(row[5].ToString()).ToString("N2"));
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
SELECT
t.nome_credor,
p.fonte_recurso,
p.codigo_acompanhamento_orcamentario,
p.subfuncao,
p.rubrica,
SUM(p.valor_pagamento)::DECIMAL AS transferido
FROM PAD.pagamento p
INNER JOIN PAD.credor t ON t.credor = p.credor AND t.remessa = {remessa}
WHERE p.remessa = {remessa}
AND p.rubrica LIKE '__7170%'
AND p.funcao = 10
AND p.data_pagamento BETWEEN '{data_inicial}' AND '{data_final}'
GROUP BY
	t.nome_credor,
	p.fonte_recurso,
	p.codigo_acompanhamento_orcamentario,
	p.subfuncao,
	p.rubrica
                            ";

        DataTable dt = new DataTable();
        dt.Columns.Add("nome_credor", typeof(string));
        dt.Columns.Add("fonte_recurso", typeof(int));
        dt.Columns.Add("codigo_acompanhamento_orcamentario", typeof(int));
        dt.Columns.Add("subfuncao", typeof(int));
        dt.Columns.Add("rubrica", typeof(string));
        dt.Columns.Add("transferido", typeof(decimal));

        using(NpgsqlCommand cmd = new(sql, _conn))
        using(NpgsqlDataReader reader = cmd.ExecuteReader())
        {
            while(reader.Read())
            {
                DataRow row = dt.NewRow();
                row["nome_credor"] = reader.GetString(0);
                row["fonte_recurso"] = reader.GetInt16(1);
                row["codigo_acompanhamento_orcamentario"] = reader.GetInt16(2);
                row["subfuncao"] = reader.GetInt16(3);
                row["rubrica"] = reader.GetString(4);
                row["transferido"] = reader.GetDecimal(5);
                dt.Rows.Add(row);
            }
        }
        BuilPdf(dt);
    }
}
