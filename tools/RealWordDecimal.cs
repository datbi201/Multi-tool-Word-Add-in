// Rev0.9.6.1: thử trên Word thật lỗi người dùng báo: ô bảng "100,0 %" trong tài liệu tiếng Việt bị đề xuất đổi sang 100.0
// vì Word gán ngôn ngữ kiểm lỗi tiếng Anh cho cả tài liệu. Mở một phiên Word ẩn riêng qua COM, tài liệu tạm, không lưu, không đụng Cài đặt của người dùng.
using System;
using System.Diagnostics;
using System.Linq;
using System.Threading;
using TroLyKyThuat;

static class RealWordDecimal
{
    static int fails = 0, total = 0;
    static void Eq(object a, object b, string name)
    {
        total++; bool ok = Equals(a, b); if (!ok) fails++;
        Console.WriteLine((ok ? "PASS " : "FAIL ") + name + (ok ? "" : "  (nhận " + a + ", mong " + b + ")"));
    }

    static void Build(dynamic word, string intro, string[,] cells)
    {
        dynamic d = word.Documents.Add();
        word.Selection.TypeText(intro);
        word.Selection.TypeParagraph();
        dynamic t = d.Tables.Add(word.Selection.Range, cells.GetLength(0), cells.GetLength(1));
        for (int r = 0; r < cells.GetLength(0); r++)
            for (int c = 0; c < cells.GetLength(1); c++)
                t.Cell(r + 1, c + 1).Range.Text = cells[r, c];
        d.Content.LanguageID = 1033;   // en-US cho cả tài liệu, giống tài liệu của người dùng
    }

    static string NumRows(RvResult res)
    {
        return string.Join("|", res.Rows.Where(r => r.Cat == "num").Select(r => r.Before + "→" + (r.FixShow != null && r.FixShow.Length > 0 ? r.FixShow[0] : "")).ToArray());
    }

    [STAThread]
    static int Main()
    {
        var before = Process.GetProcessesByName("WINWORD").Select(p => p.Id).ToArray();
        dynamic word = Activator.CreateInstance(Type.GetTypeFromProgID("Word.Application"));
        Thread.Sleep(1500);
        var mine = Process.GetProcessesByName("WINWORD").Select(p => p.Id).Where(id => !before.Contains(id)).ToArray();
        word.Visible = false; word.DisplayAlerts = 0;
        try
        {
            var st = new AppSettings();
            st.RvScope = "all"; st.RvNumStyle = "auto"; st.RvNumTbl = true; st.NumDec = "keep";

            Build(word, "Bảng tổng hợp thị phần các khu vực trên thế giới theo kịch bản cơ sở của nhóm nghiên cứu.",
                new string[,] { { "Phần còn lại thế giới (Trung Đông, Úc)", "3,0 %", "22,5 %" }, { "Tổng cộng toàn cầu", "100,0 %", "22,4 %" } });
            var rv = new WordReview((object)word);
            string vi = NumRows(rv.Scan(st));
            Eq(vi.Contains("100,0→"), false, "Tài liệu tiếng Việt, Word gán tiếng Anh: không đề xuất đổi 100,0 trong ô bảng (mục số: " + (vi.Length == 0 ? "không có" : vi) + ")");
            Eq(vi.Contains("22,5→") || vi.Contains("3,0→"), false, "Tài liệu tiếng Việt: các ô số khác cũng giữ dấu phẩy");
            word.ActiveDocument.Close(0);

            Build(word, "Bảng tổng hợp thị phần các khu vực trên thế giới theo kịch bản cơ sở của nhóm nghiên cứu.",
                new string[,] { { "Tổng cộng toàn cầu", "100.0 %", "22.4 %" } });
            string viUs = NumRows(new WordReview((object)word).Scan(st));
            Eq(viUs.Contains("100.0→100,0"), true, "Tài liệu tiếng Việt có ô dấu Mỹ 100.0: đề xuất 100,0 (mục số: " + viUs + ")");
            word.ActiveDocument.Close(0);

            Build(word, "The table summarizes the market share of each region in the base case of the study.",
                new string[,] { { "Rest of the world (Middle East, Australia)", "3,0 %", "22,5 %" }, { "Global total of the market", "100,0 %", "22,4 %" } });
            string en = NumRows(new WordReview((object)word).Scan(st));
            Eq(en.Contains("100,0→100.0"), true, "Tài liệu tiếng Anh: ô 100,0 vẫn được đề xuất 100.0 (mục số: " + en + ")");
            word.ActiveDocument.Close(0);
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
