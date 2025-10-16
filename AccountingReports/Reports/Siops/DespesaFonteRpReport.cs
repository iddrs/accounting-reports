using Npgsql;
using QuestPDF.Fluent;
using QuestPDF.Helpers;
using QuestPDF.Infrastructure;
using System.Data;

namespace AccountingReports.Reports.Siops;

internal class DespesaFonteRpReport : IReport
{
    private NpgsqlConnection _conn;

    private string _title = "Despesa por fonte e RP - SIOPS";

    private string _remessa;

    private Document? _document = null;
    public DespesaFonteRpReport(NpgsqlConnection conn)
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
                                header.Cell().Row(1).Column(1).ColumnSpan(2).Element(HeaderStyle).Text("FR");
                                header.Cell().Row(1).Column(2).ColumnSpan(2).Element(HeaderStyle).Text("Ano");
                                header.Cell().Row(1).RowSpan(2).Column(3).Element(HeaderStyle).Text("Saldo inicial");
                                header.Cell().Row(1).RowSpan(2).Column(5).Element(HeaderStyle).Text("Pago");
                                header.Cell().Row(1).RowSpan(2).Column(7).Element(HeaderStyle).Text("Cancelado");
                                header.Cell().Row(1).RowSpan(2).Column(9).Element(HeaderStyle).Text("Saldo final");
                                header.Cell().Row(2).Column(3).Element(HeaderStyle).Text("Proc");
                                header.Cell().Row(2).Column(4).Element(HeaderStyle).AlignRight().Text("Não proc");
                                header.Cell().Row(2).Column(5).Element(HeaderStyle).AlignRight().Text("Proc");
                                header.Cell().Row(2).Column(6).Element(HeaderStyle).AlignRight().Text("Não proc");
                                header.Cell().Row(2).Column(7).Element(HeaderStyle).AlignRight().Text("Proc");
                                header.Cell().Row(2).Column(8).Element(HeaderStyle).AlignRight().Text("Não proc");
                                header.Cell().Row(2).Column(9).Element(HeaderStyle).AlignRight().Text("Proc");
                                header.Cell().Row(2).Column(10).Element(HeaderStyle).AlignRight().Text("Não proc");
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
                                table.Cell().Row(r).Column(2).Element(CellStyle).AlignRight().Text(row[1].ToString());
                                table.Cell().Row(r).Column(3).Element(CellStyle).AlignRight().Text(decimal.Parse(row[2].ToString()).ToString("N2"));
                                table.Cell().Row(r).Column(4).Element(CellStyle).AlignRight().Text(decimal.Parse(row[3].ToString()).ToString("N2"));
                                table.Cell().Row(r).Column(5).Element(CellStyle).AlignRight().Text(decimal.Parse(row[4].ToString()).ToString("N2"));
                                table.Cell().Row(r).Column(6).Element(CellStyle).AlignRight().Text(decimal.Parse(row[5].ToString()).ToString("N2"));
                                table.Cell().Row(r).Column(7).Element(CellStyle).AlignRight().Text(decimal.Parse(row[6].ToString()).ToString("N2"));
                                table.Cell().Row(r).Column(8).Element(CellStyle).AlignRight().Text(decimal.Parse(row[7].ToString()).ToString("N2"));
                                table.Cell().Row(r).Column(9).Element(CellStyle).AlignRight().Text(decimal.Parse(row[8].ToString()).ToString("N2"));
                                table.Cell().Row(r).Column(10).Element(CellStyle).AlignRight().Text(decimal.Parse(row[9].ToString()).ToString("N2"));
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
remessa,
CASE fonte_recurso
	WHEN 500 THEN 'ASPS'
	WHEN 502 THEN 'ASPS'
	WHEN 600 THEN 'Federal Manutenção'
	WHEN 602 THEN 'Federal Manutenção Covid'
	WHEN 601 THEN 'Federal Estruturação'
	WHEN 603 THEN 'Federal Estruturação Covid'
	WHEN 604 THEN 'Federal Piso ACS/ACE'
	WHEN 605 THEN 'Federal Piso Enfermagem'
	WHEN 621 THEN 'Estadual'
	WHEN 631 THEN 'Convênios'
	WHEN 632 THEN 'Convênios'
	WHEN 633 THEN 'Convênios'
	WHEN 636 THEN 'Convênios'
	WHEN 659 THEN 'Outros' ELSE 'Não configurada' END AS fonte,
ano_empenho, SUM(saldo_inicial_processado) AS saldo_inicial_rpp,
SUM(saldo_inicial_nao_processado) AS saldo_inicial_rpnp,
SUM(processado_pago) AS pago_rpp,
SUM(nao_processado_pago) AS pago_rpnp,
SUM(processado_cancelado) AS cancelado_rpp,
SUM(nao_processado_cancelado) AS cancelado_rpnp,
SUM(saldo_final_processado) AS saldo_final_rpp,
SUM(saldo_final_nao_processado) AS saldo_final_rpnp
FROM pad.restos_pagar
WHERE 
	(fonte_recurso IN (500, 502) AND codigo_acompanhamento_orcamentario = 1002) OR
	(fonte_recurso BETWEEN 600 AND 659)
GROUP BY remessa, fonte_recurso, ano_empenho
ORDER BY ano_empenho ASC
)
SELECT
fonte, ano_empenho, saldo_inicial_rpp, saldo_inicial_rpnp, pago_rpp, pago_rpnp, cancelado_rpp, cancelado_rpnp, saldo_final_rpp, saldo_final_rpnp
FROM t1 WHERE remessa = {remessa}
                            ";

        DataTable dt = new DataTable();
        dt.Columns.Add("fonte", typeof(string));
        dt.Columns.Add("ano_empenho", typeof(int));
        dt.Columns.Add("saldo_inicial_rpp", typeof(decimal));
        dt.Columns.Add("saldo_inicial_rpnp", typeof(decimal));
        dt.Columns.Add("pago_rpp", typeof(decimal));
        dt.Columns.Add("pago_rpnp", typeof(decimal));
        dt.Columns.Add("cancelado_rpp", typeof(decimal));
        dt.Columns.Add("cancelado_rpnp", typeof(decimal));
        dt.Columns.Add("saldo_final_rpp", typeof(decimal));
        dt.Columns.Add("saldo_final_rpnp", typeof(decimal));

        using(NpgsqlCommand cmd = new(sql, _conn))
        using(NpgsqlDataReader reader = cmd.ExecuteReader())
        {
            while(reader.Read())
            {
                DataRow row = dt.NewRow();
                row["fonte"] = reader.GetString(0);
                row["ano_empenho"] = reader.GetInt16(1);
                row["saldo_inicial_rpp"] = reader.GetDecimal(2);
                row["saldo_inicial_rpnp"] = reader.GetDecimal(3);
                row["pago_rpp"] = reader.GetDecimal(4);
                row["pago_rpnp"] = reader.GetDecimal(5);
                row["cancelado_rpp"] = reader.GetDecimal(6);
                row["cancelado_rpnp"] = reader.GetDecimal(7);
                row["saldo_final_rpp"] = reader.GetDecimal(8);
                row["saldo_final_rpnp"] = reader.GetDecimal(9);
                dt.Rows.Add(row);
            }
        }
        BuilPdf(dt);
    }
}
