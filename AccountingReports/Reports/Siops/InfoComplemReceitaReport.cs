using Npgsql;
using QuestPDF.Fluent;
using QuestPDF.Helpers;
using QuestPDF.Infrastructure;
using System.Data;

namespace AccountingReports.Reports.Siops;

internal class InfoComplemReceitaReport : IReport
{
    private NpgsqlConnection _conn;

    private string _title = "Informações complementares da receita - SIOPS";

    private string _remessa;

    private Document? _document = null;
    public InfoComplemReceitaReport(NpgsqlConnection conn)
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

                                header.Cell().Row(1).Column(1).Element(HeaderStyle).Text("Linha");
                                header.Cell().Row(1).Column(2).Element(HeaderStyle).AlignRight().Text("Previsão inicial");
                                header.Cell().Row(1).Column(3).Element(HeaderStyle).AlignRight().Text("Previsão atualizada");
                                header.Cell().Row(1).Column(4).Element(HeaderStyle).AlignRight().Text("Realizado");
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
                                table.Cell().Row(r).Column(2).Element(CellStyle).AlignRight().Text(decimal.Parse(row[1].ToString()).ToString("N2"));
                                table.Cell().Row(r).Column(3).Element(CellStyle).AlignRight().Text(decimal.Parse(row[2].ToString()).ToString("N2"));
                                table.Cell().Row(r).Column(4).Element(CellStyle).AlignRight().Text(decimal.Parse(row[3].ToString()).ToString("N2"));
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
SELECT
'Rendimentos Federal' AS linha,
SUM(receita_orcada)::DECIMAL AS previsao_inicial,
SUM(previsao_atualizada)::DECIMAL AS previsao_atualizada,
SUM(receita_realizada)::DECIMAL AS realizado
FROM PAD.bal_rec
WHERE remessa = {remessa}
AND natureza_receita LIKE '1321%'
AND fonte_recurso BETWEEN 600 AND 605
UNION ALL
SELECT
'Rendimentos Estadual' AS linha,
SUM(receita_orcada)::DECIMAL AS previsao_inicial,
SUM(previsao_atualizada)::DECIMAL AS previsao_atualizada,
SUM(receita_realizada)::DECIMAL AS realizado
FROM PAD.bal_rec
WHERE remessa = {remessa}
AND natureza_receita LIKE '1321%'
AND fonte_recurso BETWEEN 621 AND 632
                            ";

        DataTable dt = new DataTable();
        dt.Columns.Add("linha", typeof(string));
        dt.Columns.Add("previsao_inicial", typeof(decimal));
        dt.Columns.Add("previsao_atualizada", typeof(decimal));
        dt.Columns.Add("realizado", typeof(decimal));

        using(NpgsqlCommand cmd = new(sql, _conn))
        using(NpgsqlDataReader reader = cmd.ExecuteReader())
        {
            while(reader.Read())
            {
                DataRow row = dt.NewRow();
                row["linha"] = reader.GetString(0);
                row["previsao_inicial"] = reader.GetDecimal(1);
                row["previsao_atualizada"] = reader.GetDecimal(2);
                row["realizado"] = reader.GetDecimal(3);
                dt.Rows.Add(row);
            }
        }
        BuilPdf(dt);
    }
}
