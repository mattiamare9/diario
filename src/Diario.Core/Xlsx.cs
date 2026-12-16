using System.Globalization;
using System.IO.Compression;
using System.Text;

namespace Diario.Core;

/// <summary>Cella: valore (testo, numero, booleano o null) e stile (indice in Xlsx.Stili).</summary>
public sealed record Cella(object? V, int S);

/// <summary>Foglio: righe di celle (una riga null = riga vuota), larghezze facoltative delle colonne.</summary>
public sealed record Foglio(string Nome, IReadOnlyList<IReadOnlyList<Cella?>?> Righe, IReadOnlyList<double>? Larghezze = null);

/// <summary>Scrittura diretta di file .xlsx (Open XML), senza Excel e senza COM: port di Write-Xlsx, stesso XML.</summary>
public static class Xlsx
{
    public static readonly IReadOnlyDictionary<string, int> Stili = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase)
    {
        ["Normale"] = 0, ["Intestazione"] = 1, ["Titolo"] = 2, ["Ora"] = 3, ["Durata"] = 4, ["Decimali"] = 5, ["Intero"] = 6, ["Grigio"] = 7, ["Corsivo"] = 8,
        ["PA"] = 9, ["PB"] = 10, ["PC"] = 11, ["PD"] = 12, ["PE"] = 13, ["Testo"] = 14, ["OraP"] = 15, ["DurataP"] = 16, ["TestoP"] = 17, ["OraT"] = 18, ["DurataT"] = 19, ["TestoT"] = 20,
        ["DecRosso"] = 21, ["OreMin"] = 22, ["Grassetto"] = 23, ["TestoG"] = 24,
    };

    public static Cella C(object? v, string stile = "Normale") => new(v, Stili[stile]);

    static string Xml(string? t)
    {
        if (t is null) return "";
        var sb = new StringBuilder();
        foreach (var ch in t)
        {
            if ((ch < 32 && ch != 9 && ch != 10 && ch != 13) || ch == '￾' || ch == '￿') continue;
            sb.Append(ch switch { '&' => "&amp;", '<' => "&lt;", '>' => "&gt;", '"' => "&quot;", _ => ch.ToString() });
        }
        return sb.ToString();
    }

    public static string Colonna(int n)
    {
        var s = "";
        while (n > 0) { var m = (n - 1) % 26; s = (char)(65 + m) + s; n = (n - 1) / 26; }
        return s;
    }

    // numFmt, font, fill, border, allineamento
    static readonly (int, int, int, int, string)[] Xf =
    [
        (0, 0, 0, 0, ""), (0, 1, 2, 1, "vertical=\"center\" wrapText=\"1\""), (0, 2, 0, 0, ""), (164, 0, 0, 1, "horizontal=\"center\" vertical=\"top\""), (165, 0, 0, 1, "horizontal=\"center\" vertical=\"top\""),
        (166, 0, 0, 1, "vertical=\"top\""), (3, 0, 0, 1, "vertical=\"top\""), (0, 3, 0, 0, ""), (0, 4, 0, 0, ""),
        (0, 1, 5, 1, "horizontal=\"center\" vertical=\"top\""), (0, 1, 6, 1, "horizontal=\"center\" vertical=\"top\""), (0, 5, 7, 1, "horizontal=\"center\" vertical=\"top\""), (0, 1, 8, 1, "horizontal=\"center\" vertical=\"top\""), (0, 1, 9, 1, "horizontal=\"center\" vertical=\"top\""),
        (0, 0, 0, 1, "vertical=\"top\" wrapText=\"1\""), (164, 3, 3, 1, "horizontal=\"center\" vertical=\"top\""), (165, 3, 3, 1, "horizontal=\"center\" vertical=\"top\""), (0, 3, 3, 1, "vertical=\"top\" wrapText=\"1\""),
        (164, 0, 4, 1, "horizontal=\"center\" vertical=\"top\""), (165, 0, 4, 1, "horizontal=\"center\" vertical=\"top\""), (0, 0, 4, 1, "vertical=\"top\" wrapText=\"1\""),
        (168, 0, 0, 1, "vertical=\"top\""), (167, 0, 0, 1, "horizontal=\"center\" vertical=\"top\""), (0, 5, 0, 0, ""), (0, 6, 0, 0, ""),
    ];

    const string Intesta = "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>";

    public static void Scrivi(string percorso, IReadOnlyList<Foglio> fogli)
    {
        var inv = CultureInfo.InvariantCulture;
        var utf8 = new UTF8Encoding(false);
        var tmp = percorso + ".tmp";
        if (File.Exists(tmp)) File.Delete(tmp);
        using (var fs = new FileStream(tmp, FileMode.CreateNew))
        using (var zip = new ZipArchive(fs, ZipArchiveMode.Create))
        {
            void Parte(string nome, string testo)
            {
                using var st = zip.CreateEntry(nome).Open();
                st.Write(utf8.GetBytes(testo));
            }
            int n = fogli.Count;
            var ct = new StringBuilder(Intesta + "<Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\"><Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/><Default Extension=\"xml\" ContentType=\"application/xml\"/><Override PartName=\"/xl/workbook.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml\"/><Override PartName=\"/xl/styles.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml\"/>");
            for (int i = 1; i <= n; i++) ct.Append($"<Override PartName=\"/xl/worksheets/sheet{i}.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml\"/>");
            ct.Append("<Override PartName=\"/docProps/core.xml\" ContentType=\"application/vnd.openxmlformats-package.core-properties+xml\"/></Types>");
            Parte("[Content_Types].xml", ct.ToString());
            Parte("_rels/.rels", Intesta + "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\"><Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument\" Target=\"xl/workbook.xml\"/><Relationship Id=\"rId2\" Type=\"http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties\" Target=\"docProps/core.xml\"/></Relationships>");
            var ora = DateTime.UtcNow.ToString("yyyy-MM-ddTHH:mm:ssZ", inv);
            Parte("docProps/core.xml", Intesta + "<cp:coreProperties xmlns:cp=\"http://schemas.openxmlformats.org/package/2006/metadata/core-properties\" xmlns:dc=\"http://purl.org/dc/elements/1.1/\" xmlns:dcterms=\"http://purl.org/dc/terms/\" xmlns:xsi=\"http://www.w3.org/2001/XMLSchema-instance\"><dc:creator>SAFETIA</dc:creator><dcterms:created xsi:type=\"dcterms:W3CDTF\">" + ora + "</dcterms:created></cp:coreProperties>");
            var wb = new StringBuilder(Intesta + "<workbook xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\"><sheets>");
            var rels = new StringBuilder(Intesta + "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">");
            for (int i = 1; i <= n; i++)
            {
                var nome = Ps.Replace(fogli[i - 1].Nome, @"[\[\]\*\?/\\:]", "-");
                if (nome.Length > 31) nome = nome[..31];
                wb.Append($"<sheet name=\"{Xml(nome)}\" sheetId=\"{i}\" r:id=\"rId{i}\"/>");
                rels.Append($"<Relationship Id=\"rId{i}\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet\" Target=\"worksheets/sheet{i}.xml\"/>");
            }
            wb.Append("</sheets></workbook>");
            rels.Append($"<Relationship Id=\"rId{n + 1}\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles\" Target=\"styles.xml\"/></Relationships>");
            Parte("xl/workbook.xml", wb.ToString());
            Parte("xl/_rels/workbook.xml.rels", rels.ToString());

            var st = new StringBuilder(Intesta + "<styleSheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\">" +
                "<numFmts count=\"5\"><numFmt numFmtId=\"164\" formatCode=\"hh:mm\"/><numFmt numFmtId=\"165\" formatCode=\"[h]:mm:ss\"/><numFmt numFmtId=\"166\" formatCode=\"#,##0.00\"/><numFmt numFmtId=\"167\" formatCode=\"[h]:mm\"/><numFmt numFmtId=\"168\" formatCode=\"#,##0.00;[Red]-#,##0.00\"/></numFmts>" +
                "<fonts count=\"7\"><font><sz val=\"11\"/><name val=\"Calibri\"/></font><font><b/><sz val=\"11\"/><color rgb=\"FFFFFFFF\"/><name val=\"Calibri\"/></font><font><b/><sz val=\"14\"/><color rgb=\"FFE94E1B\"/><name val=\"Calibri\"/></font>" +
                "<font><sz val=\"11\"/><color rgb=\"FF808080\"/><name val=\"Calibri\"/></font><font><i/><sz val=\"11\"/><color rgb=\"FF4A4A49\"/><name val=\"Calibri\"/></font><font><b/><sz val=\"11\"/><name val=\"Calibri\"/></font><font><b/><sz val=\"12\"/><color rgb=\"FF4A4A49\"/><name val=\"Calibri\"/></font></fonts>" +
                "<fills count=\"11\"><fill><patternFill patternType=\"none\"/></fill><fill><patternFill patternType=\"gray125\"/></fill>");
            foreach (var c in new[] { "FFE94E1B", "FFECECEC", "FFE2EEFB", "FFC00000", "FFE94E1B", "FFF2C200", "FF2F75B5", "FF808080", "FFFFF8E1" })
                st.Append($"<fill><patternFill patternType=\"solid\"><fgColor rgb=\"{c}\"/><bgColor indexed=\"64\"/></patternFill></fill>");
            st.Append("</fills><borders count=\"2\"><border><left/><right/><top/><bottom/><diagonal/></border><border><left style=\"thin\"><color rgb=\"FFD6D6D6\"/></left><right style=\"thin\"><color rgb=\"FFD6D6D6\"/></right><top style=\"thin\"><color rgb=\"FFD6D6D6\"/></top><bottom style=\"thin\"><color rgb=\"FFD6D6D6\"/></bottom><diagonal/></border></borders>" +
                "<cellStyleXfs count=\"1\"><xf numFmtId=\"0\" fontId=\"0\" fillId=\"0\" borderId=\"0\"/></cellStyleXfs><cellXfs count=\"25\">");
            foreach (var (nf, fo, fi, bo, al) in Xf)
            {
                st.Append($"<xf numFmtId=\"{nf}\" fontId=\"{fo}\" fillId=\"{fi}\" borderId=\"{bo}\" xfId=\"0\"");
                if (nf != 0) st.Append(" applyNumberFormat=\"1\"");
                if (fo != 0) st.Append(" applyFont=\"1\"");
                if (fi != 0) st.Append(" applyFill=\"1\"");
                if (bo != 0) st.Append(" applyBorder=\"1\"");
                st.Append(al != "" ? $" applyAlignment=\"1\"><alignment {al}/></xf>" : "/>");
            }
            st.Append("</cellXfs><cellStyles count=\"1\"><cellStyle name=\"Normal\" xfId=\"0\" builtinId=\"0\"/></cellStyles></styleSheet>");
            Parte("xl/styles.xml", st.ToString());

            for (int i = 1; i <= n; i++)
            {
                var f = fogli[i - 1];
                var sb = new StringBuilder(Intesta + "<worksheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\">");
                if (f.Larghezze is { Count: > 0 })
                {
                    sb.Append("<cols>");
                    for (int k = 1; k <= f.Larghezze.Count; k++) sb.Append($"<col min=\"{k}\" max=\"{k}\" width=\"{f.Larghezze[k - 1].ToString("0.##", inv)}\" customWidth=\"1\"/>");
                    sb.Append("</cols>");
                }
                sb.Append("<sheetData>");
                for (int r = 1; r <= f.Righe.Count; r++)
                {
                    var riga = f.Righe[r - 1];
                    if (riga is null) continue;
                    sb.Append($"<row r=\"{r}\">");
                    for (int c = 1; c <= riga.Count; c++)
                    {
                        var cella = riga[c - 1];
                        if (cella is null) continue;
                        var rif = Colonna(c) + r;
                        var s = cella.S;
                        switch (cella.V)
                        {
                            case null or "":
                                if (s != 0) sb.Append($"<c r=\"{rif}\" s=\"{s}\"/>");
                                break;
                            case string t:
                                sb.Append($"<c r=\"{rif}\" s=\"{s}\" t=\"inlineStr\"><is><t xml:space=\"preserve\">{Xml(t)}</t></is></c>");
                                break;
                            case bool b:
                                sb.Append($"<c r=\"{rif}\" s=\"{s}\" t=\"b\"><v>{(b ? 1 : 0)}</v></c>");
                                break;
                            default:
                                sb.Append($"<c r=\"{rif}\" s=\"{s}\"><v>{Convert.ToDouble(cella.V, inv).ToString("R", inv)}</v></c>");
                                break;
                        }
                    }
                    sb.Append("</row>");
                }
                sb.Append("</sheetData></worksheet>");
                Parte($"xl/worksheets/sheet{i}.xml", sb.ToString());
            }
        }
        File.Move(tmp, percorso, true);
    }
}
