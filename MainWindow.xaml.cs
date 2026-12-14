using Microsoft.Win32;
using System.IO;
using System.Text;
using System.Text.RegularExpressions;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Data;
using System.Windows.Documents;
using System.Windows.Input;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using System.Windows.Navigation;
using System.Windows.Shapes;
using Path = System.IO.Path;


namespace WpfApp1
{
    public partial class MainWindow : Window
    {
        List<string> danhSachVanBanDaThem = new List<string>();
        public static HashSet<string> ChiaTu(string text, int n)
        {
            var soChu = new HashSet<string>();
            if (string.IsNullOrWhiteSpace(text) || n <= 0)
                return soChu;
            string chuoiDaChinh = Regex.Replace(text.ToLower(), @"[^\w\s]", "");
            string[] chu = chuoiDaChinh.Split(new[] { ' ', '\r', '\n', '\t' }, StringSplitOptions.RemoveEmptyEntries);
            if (chu.Length >= n)
                for (int i = 0; i <= chu.Length - n; i++)
                {
                    string soTu = string.Join(" ", chu.Skip(i).Take(n));
                    soChu.Add(soTu);
                }
            return soChu;
        }
        private void MauNut(string nutChon)
        {
            btnN3.Background = Brushes.LightGray;
            btnN4.Background = Brushes.LightGray;
            if (nutChon == "3")
                btnN3.Background = Brushes.Gold;
            else if (nutChon == "4")
                btnN4.Background = Brushes.Gold;
        }

        private int selectedN = 3;
        public MainWindow()
        {
            InitializeComponent();
            MauNut("3");
        }

        private void Btn3_Click(object sender, RoutedEventArgs e)
        {
            selectedN = 3;
            MauNut("3");
        }

        private void Btn4_Click(object sender, RoutedEventArgs e)
        {
            selectedN = 4;
            MauNut("4");

        }
        private void BtnCheck_Click(object sender, RoutedEventArgs e)
        {

            string vanBan2 = new TextRange(txtVanBan2.Document.ContentStart, txtVanBan2.Document.ContentEnd).Text;

            if (string.IsNullOrWhiteSpace(vanBan2))//kiểm tra xem văn bản đã được nhập chưa
            {
                MessageBox.Show("Vui lòng nhập đầy đủ văn bản để có thể kiểm tra!!!", "Cảnh Báo", MessageBoxButton.OK, MessageBoxImage.Warning);
                return;
            }

            int n = selectedN;

            double max = -1;
            int viTri = -1;


            for (int i = 0; i < danhSachVanBanDaThem.Count; i++)
            {
                double diem = TinhTuongDong(danhSachVanBanDaThem[i], vanBan2, n);

                if (diem > max)
                {
                    max = diem;
                    viTri = i;
                }
            }
            if (viTri == -1)
                return;

            string vanBanTuongDongCaoNhat = danhSachVanBanDaThem[viTri];

            double tyLe = TinhTuongDong(vanBanTuongDongCaoNhat, vanBan2, n);
            txtDiem.Text = $"{tyLe:F2}%";
            if (tyLe > 0 && tyLe < 15)
            {
                MessageBox.Show("Tỷ lệ tương đồng thấp !");
            }
            else if (tyLe >= 15 && tyLe < 30)
            {
                MessageBox.Show("Tỷ lệ tương đồng trung bình !");
            }
            else if (tyLe >= 30 && tyLe <= 100)
            {
                MessageBox.Show("Tỷ lệ tương đồng cao !");
            }

            HashSet<string> ban1 = ChiaTu(vanBanTuongDongCaoNhat, n); // tim cac n-gram giong nhau
            HashSet<string> ban2 = ChiaTu(vanBan2, n);

            HashSet<string> tapChung = new HashSet<string>(ban1);
            tapChung.Intersect(ban2); // dua vao 1 ds moi

            txtVanBan1.Document.Blocks.Clear();
            txtKetQua.Document.Blocks.Clear();

            ToMau(txtVanBan1, vanBanTuongDongCaoNhat, n, tapChung, vanBanTuongDongCaoNhat, viTri + 1);
            ToMau(txtKetQua, vanBan2, n, tapChung, vanBanTuongDongCaoNhat, viTri + 1);

            hienKetLuan(tyLe);

        }
        private double TinhTuongDong(string vanBan1, string vanBan2, int n)
        {
            HashSet<string> vb1 = ChiaTu(vanBan1, n);
            HashSet<string> vb2 = ChiaTu(vanBan2, n);

            if (vb1.Count == 0 && vb2.Count == 0)
                return 00.0;

            int giongNhau = vb1.Intersect(vb2).Count();
            int khachNhau = vb1.Union(vb2).Count();

            return (double)giongNhau / khachNhau * 100;
        }

        private void ToMau(RichTextBox rtb, string vanBan, int n, HashSet<string> tapChung, string tenFile, int soThuTu)
        {
            new TextRange(rtb.Document.ContentStart, rtb.Document.ContentEnd).ApplyPropertyValue(TextElement.BackgroundProperty, Brushes.Transparent); // xoa nen mau da kiem tra lan truoc

            var demTu = Regex.Matches(vanBan, @"\w+").Cast<Match>().ToList();//tach tung tu

            HashSet<int> viTriHienTai = new HashSet<int>();// vi tri to mau

            for (int i = 0; i <= demTu.Count - n; i++)
            {
                string cum = string.Join(" ", demTu.Skip(i).Take(n).Select(m => m.Value.ToLowerInvariant()));
                if (tapChung.Contains(cum))
                {
                    for (int j = i; j < i + n; j++) //kiem tra vi tri giong nhau
                    {
                        viTriHienTai.Add(j);
                    }
                }
            }
            //hien thi van ban 
            Paragraph tieuDe = new Paragraph();

            tieuDe.Inlines.Add(new Run("VĂN BẢN " + soThuTu + " : ")
            {
                //FontWeight = FontWeights.Black, Foreground= Brushes.Yellow

            });
            rtb.Document.Blocks.Add(tieuDe);

            Paragraph p = new Paragraph(); // tao van ban 

            int viTri = 0;

            for (int i = 0; i < demTu.Count; i++) //duyet tung cum n-gram
            {
                Match m = demTu[i];

                if (m.Index > viTri)// gu lai khoang trang va dau 
                {
                    p.Inlines.Add(new Run(vanBan.Substring(viTri, m.Index - viTri)));
                }

                Run run = new Run(m.Value);

                if (viTriHienTai.Contains(i)) //cum n-gram giong nhau thi to vang
                {
                    run.Background = Brushes.Yellow;
                    run.Foreground = Brushes.Black;
                }
                p.Inlines.Add(run);
                viTri = m.Index + m.Length;
            }

            if (viTri < vanBan.Length) // nhung phan con lai cua van ban 
                p.Inlines.Add(new Run(vanBan.Substring(viTri)));


            rtb.Document.Blocks.Add(p);


        }
        private TextPointer LayViTri(RichTextBox rtb, int offset)
        {
            TextPointer p = rtb.Document.ContentStart;
            int dem = 0;

            while (p != null)
            {
                if (p.GetPointerContext(LogicalDirection.Forward) == TextPointerContext.Text)
                {
                    string run = p.GetTextInRun(LogicalDirection.Forward);

                    if (offset >= dem && offset <= dem + run.Length)
                    {
                        return p.GetPositionAtOffset(offset - dem, LogicalDirection.Forward);
                    }
                    dem += run.Length;
                }
                p = p.GetNextContextPosition(LogicalDirection.Forward);// di chuyen con tro den vi tri tiep theo
            }
            return null;
        }
        private void txtVanBan1_TextChanged(object sender, TextChangedEventArgs e)
        {
            txtDiem.Text = new TextRange(txtVanBan1.Document.ContentStart, txtVanBan1.Document.ContentEnd).Text;
        }

        private void txtVanBan2_TextChanged(object sender, TextChangedEventArgs e)
        {
            txtDiem.Text = new TextRange(txtVanBan2.Document.ContentStart, txtVanBan2.Document.ContentEnd).Text;
        }
        private void hienKetLuan(double tyLe)
        {
            if (tyLe >= 30)
                txt_KetLuan.Text = "Tỷ lệ tương đồng cao, tài liệu này đang đạo văn!";
            else if (tyLe > 15 && tyLe < 30)
                txt_KetLuan.Text = "Tỷ lệ tương đồng trung bình, có thể đang đạo văn.";
            else
                txt_KetLuan.Text = "Tỷ lệ tương đồng còn thấp, chưa thể nhận định là đạo văn.";
        }

        private void LoadFile(RichTextBox txtbox)
        {
            if (txtbox == txtVanBan1)
            {
                string thuMucDanhSach = timThuMucDanhSach();
                string thuMuc = Path.Combine(thuMucDanhSach, "Danh sách văn bản gốc");//gọi hàm tìm thư mục để tìm thư mục danh sách chứa văn bản gốc
                //string thuMuc = @"C:\DanhSachVanBan";

                //danhSachVanBanDaThem.Clear();

                //List<string> danhSachTenFile= new List<string>();
                //List<string> danhSachDuongDan = new List<string>();

                //txtVanBan1.Document.Blocks.Clear();

                if (!Directory.Exists(thuMuc))
                {
                    MessageBox.Show("Thư mục không tồn tại!");
                    return;
                }
                danhSachVanBanDaThem.Clear();
                List<string> danhSachTenFile = new List<string>();
                List<string> danhSachDuongDan = new List<string>();
                txtVanBan1.Document.Blocks.Clear();
                QuetFileTxt(thuMuc, danhSachDuongDan);

                string[] files = Directory.GetFiles(thuMuc, "*.txt", SearchOption.TopDirectoryOnly);

                int soFileDaThem = 0;
                StringBuilder dsFileRong = new StringBuilder();

                foreach (string file in files)
                {
                    FileInfo fi = new FileInfo(file);

                    if (fi.Length == 0)
                    {
                        dsFileRong.AppendLine(fi.Name);
                        continue;
                    }

                    string noiDung = File.ReadAllText(file, Encoding.UTF8);

                    danhSachVanBanDaThem.Add(noiDung);

                    danhSachTenFile.Add(fi.Name);

                    soFileDaThem++;
                }

                // Hiển thị tên các file trong txtVanBan1
                for (int i = 0; i < danhSachVanBanDaThem.Count; i++)
                {
                    Paragraph p = new Paragraph();
                    Run tenFile = new Run(danhSachTenFile[i]);
                    tenFile.Foreground = Brushes.DodgerBlue;
                    tenFile.TextDecorations = TextDecorations.Underline;
                    tenFile.Cursor = Cursors.Hand;
                    p.Inlines.Add(new Run("VĂN BẢN " + (i + 1) + " : ")); //+danhSachTenFile[i]
                    if (i < danhSachDuongDan.Count)
                        tenFile.Tag = danhSachDuongDan[i];
                    p.Inlines.Add(tenFile);
                    txtVanBan1.Document.Blocks.Add(p);
                }

                MessageBox.Show("Đã quét " + soFileDaThem + " văn bản thành công!");

                if (dsFileRong.Length > 0)
                {
                    MessageBox.Show("Các file TXT đang trống:\n" + dsFileRong);
                }
            }

            else if (txtbox == txtVanBan2)
            {
                OpenFileDialog ofd = new OpenFileDialog();

                ofd.Title = "Chọn file văn bản dạng txt";
                ofd.Filter = "Text files (*.txt)|*.txt|All files (*.*)|*.*";
                ofd.Multiselect = false;

                if (ofd.ShowDialog() == true)
                {
                    string noiDung = File.ReadAllText(ofd.FileName, Encoding.UTF8);

                    txtVanBan2.Document.Blocks.Clear();

                    txtVanBan2.Document.Blocks.Add(new Paragraph(new Run(noiDung)));
                }
            }
        }
        private void QuetFileTxt(string thuMuc, List<string> danhSach)
        {
            if (!Directory.Exists(thuMuc))
                return;

            try
            {
                //danhSach.AddRange(
                //    Directory.GetFiles(thuMuc, "*.txt"));
                string[] files = Directory.GetFiles(thuMuc, "*.txt", SearchOption.TopDirectoryOnly);// Lấy các file .txt trong thư mục hiện tại
                danhSach.AddRange(files);
            }
            catch (UnauthorizedAccessException)
            {
                // Bỏ qua thư mục không có quyền truy cập
            }
            catch (IOException)
            {
                // Bỏ qua thư mục gặp lỗi
            }

            // Lấy các thư mục con
            string[] thuMucCon;

            try
            {
                thuMucCon = Directory.GetDirectories(thuMuc);
            }
            catch (UnauthorizedAccessException)
            {
                return;
            }
            catch (IOException)
            {
                return;
            }

            // Tiếp tục quét từng thư mục con
            foreach (string folder in thuMucCon)
            {
                QuetFileTxt(folder, danhSach);
            }
        }
        private string timThuMucDanhSach()
        {
            string currentDir = AppDomain.CurrentDomain.BaseDirectory;//lấy thư mục build hiện tại làm mốc 
            DirectoryInfo dir = new DirectoryInfo(currentDir);
            while (dir != null)
            {
                if (dir.GetFiles("*.csproj").Length > 0 || dir.GetFiles("*.sln").Length > 0)//tìm thư mục chứa các file .csproj hoặc .sln
                    return dir.FullName;//nếu thấy thì trả thư mục hiện tại
                dir = dir.Parent;//nếu không tìm thấy thì nhảy ra thư mục cha tìm tiếp
            }
            return currentDir;
        }
        private void moFile_Click(object sender, MouseButtonEventArgs e)
        {
            TextPointer viTri = txtVanBan1.GetPositionFromPoint(e.GetPosition(txtVanBan1), true);
            if (viTri == null)
                return;
            if (viTri.Parent is Run r && r.Tag is string duongDanFile)
            {
                System.Diagnostics.Process.Start(new System.Diagnostics.ProcessStartInfo(duongDanFile)
                {
                    UseShellExecute = true//mở file .txt 
                });
            }
        }
        private void btnLoad1_Click(object sender, RoutedEventArgs e)
        {
            InitializeComponent();
            LoadFile(txtVanBan1);
        }

        private void btnLoad2_Click(object sender, RoutedEventArgs e)
        {
            LoadFile(txtVanBan2);
        }




    }
}