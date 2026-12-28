// Rev0.9.6.1: thử menu Chèn số trang trên Word thật (mở một phiên Word ẩn riêng qua COM, tài liệu tạm, không lưu).
// Kiểm: mỗi kiểu chèn đúng vị trí, chọn kiểu khác thì thay số cũ, "Trang X / Y" không nhân đôi, Xóa số trang không phá chân trang tự soạn, Undo hoạt động.
// Lưu ý: trong đầu, chân trang Word thường trả kết quả trường PAGE là rỗng, nên so "chữ trừ chữ số" kèm số trường PAGE (P) và NUMPAGES (N) của từng đoạn.
using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Linq;
using System.Text.RegularExpressions;
using System.Threading;
using TroLyKyThuat;

static class RealWordPageNum
{
    static int fails = 0, total = 0;
    static void Eq(object a, object b, string name)
    {
        total++; bool ok = Equals(a, b); if (!ok) fails++;
        Console.WriteLine((ok ? "PASS " : "FAIL ") + name + (ok ? "" : "  (nhận " + a + ", mong " + b + ")"));
    }

    static int Count(dynamic hf) { return (int)hf.PageNumbers.Count; }

    /// <summary>Chữ ký của đầu/chân trang: mỗi đoạn có nội dung ghi "chữ (bỏ chữ số, gộp khoảng trắng)[P số trường PAGE, N số trường NUMPAGES]".</summary>
    static string Sig(dynamic hf)
    {
        var parts = new List<string>();
        foreach (dynamic p in hf.Range.Paragraphs)
        {
            dynamic r = p.Range;
            string t = Regex.Replace(Regex.Replace((string)r.Text ?? "", @"\d", ""), @"\s+", " ").Trim();
            int np = 0, nn = 0;
            foreach (dynamic f in r.Fields) { int ty = (int)f.Type; if (ty == 33) np++; if (ty == 26) nn++; }
            if (t.Length == 0 && np == 0 && nn == 0) continue;
            parts.Add(t + "[P" + np + "N" + nn + "]");
        }
        return string.Join("|", parts.ToArray());
    }

    [STAThread]
    static int Main()
    {
        var before = Process.GetProcessesByName("WINWORD").Select(p => p.Id).ToArray();
        Type wt = Type.GetTypeFromProgID("Word.Application");
        dynamic word = Activator.CreateInstance(wt);
        Thread.Sleep(1500);
        var mine = Process.GetProcessesByName("WINWORD").Select(p => p.Id).Where(id => !before.Contains(id)).ToArray();
        word.Visible = false; word.DisplayAlerts = 0;
        try
        {
            dynamic d = word.Documents.Add();
            for (int i = 0; i < 3; i++) { word.Selection.TypeText("Đoạn văn thử trên trang " + (i + 1) + "."); word.Selection.InsertBreak(7); }
            word.Selection.HomeKey(6);
            var L = new WordLayout((object)word);
            dynamic sec = d.Sections.Item(1);
            dynamic hdr = sec.Headers.Item(1), ftr = sec.Footers.Item(1);

            L.InsertPageNumber("pgBotC", false);
            Eq(Count(ftr), 1, "Cuối trang, ở giữa: chân trang có 1 số trang");
            Eq(Sig(ftr), "[P1N0]", "Cuối trang, ở giữa: một đoạn chỉ có trường PAGE"); Eq((int)ftr.Range.Paragraphs.Last.Alignment, 1, "Cuối trang, ở giữa: căn giữa");

            L.InsertPageNumber("pgTopR", false);
            Eq(Count(hdr), 1, "Đầu trang, bên phải: đầu trang có 1 số trang");
            Eq(Count(ftr), 0, "Đầu trang, bên phải: số trang cũ ở chân trang được thay (không còn)");
            Eq(Sig(hdr), "[P1N0]", "Đầu trang, bên phải: một đoạn chỉ có trường PAGE"); Eq((int)hdr.Range.Paragraphs.First.Alignment, 2, "Đầu trang, bên phải: căn phải");

            L.InsertPageNumber("pgBotXY", false);
            Eq(Count(hdr), 0, "Trang X / Y: số trang ở đầu trang được thay");
            Eq(Sig(ftr), "Trang /[P1N1]", "Trang X / Y: chân trang có 'Trang', trường PAGE, '/', trường NUMPAGES");
            Eq((int)ftr.Range.Paragraphs.Last.Alignment, 1, "Trang X / Y: căn giữa");
            L.InsertPageNumber("pgBotXY", false);
            Eq(Sig(ftr), "Trang /[P1N1]", "Trang X / Y bấm lần hai: không nhân đôi");

            L.InsertPageNumber("pgRemove", false);
            Eq(Count(hdr) + Count(ftr), 0, "Xóa số trang: không còn khung số trang");
            Eq(Sig(ftr), "", "Xóa số trang: đoạn 'Trang X / Y' được xóa");

            // Chân trang tự soạn có số trang lẫn chữ: xóa và chèn kiểu khác không được phá
            dynamic fr = ftr.Range; fr.Text = "Chương 1 - Trang ";
            dynamic endR = ftr.Range; endR.SetRange((int)endR.End - 1, (int)endR.End - 1);
            ftr.Range.Fields.Add(endR, 33);
            Eq(Sig(ftr), "Chương - Trang[P1N0]", "Chuẩn bị: chân trang tự soạn 'Chương 1 - Trang <PAGE>'");
            L.InsertPageNumber("pgRemove", false);
            Eq(Sig(ftr), "Chương - Trang[P1N0]", "Xóa số trang: giữ nguyên chân trang tự soạn");
            L.InsertPageNumber("pgBotXY", false);
            Eq(Sig(ftr), "Chương - Trang[P1N0]|Trang /[P1N1]", "Trang X / Y: thêm đoạn mới dưới chân trang tự soạn, không ghi đè");

            // Hoàn tác một bước
            L.InsertPageNumber("pgTopL", false);
            Eq(Count(hdr), 1, "Đầu trang, bên trái: có số trang");
            d.Undo(1);
            Eq(Count(hdr), 0, "Undo một lần bỏ thao tác chèn số trang vừa rồi");

            // Bản tiếng Anh
            L.InsertPageNumber("pgRemove", false);
            L.InsertPageNumber("pgBotXY", true);
            Eq(Sig(ftr), "Chương - Trang[P1N0]|Page of[P1N1]", "Giao diện tiếng Anh: 'Page X of Y'");

            // Ô font của thẻ Công cụ đặt font cho vùng chọn (cùng cách gọi với OnTlFont)
            word.Selection.HomeKey(6); word.Selection.EndKey(5, 1);
            word.Selection.Font.Name = "Arial";
            Eq((string)word.Selection.Font.Name, "Arial", "Đặt font cho vùng chọn: Arial");

            d.Close(0);
        }
        catch (Exception ex) { fails++; Console.WriteLine("FAIL lỗi: " + ex.Message); }
        finally
        {
            if (mine.Length == 1) { try { word.Quit(0); } catch { } }
            else Console.WriteLine("(Không đóng Word vì không xác định được phiên Word riêng của công cụ)");
        }
        Console.WriteLine(fails == 0 ? "ALL PASS (" + total + ")" : "FAILED " + fails + " / " + total);
        return fails;
    }
}
