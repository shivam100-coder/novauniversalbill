using System;
using System.Data;
using System.Drawing;
using System.Drawing.Printing;
using System.Collections.Generic;
using System.Linq;
using System.IO;
using System.Text;
using System.Windows.Forms;
using System.Web.Script.Serialization;
using System.Runtime.InteropServices;
using System.Globalization;
using PdfSharp.Pdf;
using PdfSharp.Drawing;
using System.Text.RegularExpressions;

[assembly: System.Reflection.AssemblyFileVersion("2.0.0.0")]
public class Shop {
 public string Upi="",Theme="Ocean",Signature="",Hidden="",Layout="Classic",Bank="";
 public decimal Low=5;

 public string Id=Guid.NewGuid().ToString("N"), Name="", Address="", Gstin="", Prefix="INV", Terms="Thank you for your business", Type="General", Fields="Unit", Formula="Qty * Rate", Logo="";
}
public class Line {
 public string Item;
 public Dictionary<string,string> Extra=new Dictionary<string,string>();
 public decimal Qty,Rate,Discount,Tax,Base,Due;
 public static decimal Num(string s){
  decimal v;
  if(!decimal.TryParse(s,NumberStyles.AllowDecimalPoint,CultureInfo.InvariantCulture,out v)||v<0||v>99999999999m||decimal.Round(v,4)!=v)throw new Exception("Check number (up to 4 decimal places): "+s);
  return v;
 }
 public static decimal R(decimal n){return decimal.Round(n,2,MidpointRounding.AwayFromZero);}
 public void Calculate(string formula,bool gst,bool inclusive){
  if(Qty<=0||Tax>100||Discount>100||string.IsNullOrWhiteSpace(Item))throw new Exception("Enter item, positive quantity and percentages from 0 to 100.");
  string expr=Regex.Replace(formula,@"[A-Za-z_][A-Za-z0-9_]*",m=>{
   string k=m.Value;
   if(k=="Qty")return Qty.ToString();
   if(k=="Rate")return Rate.ToString();
   if(!Extra.ContainsKey(k))throw new Exception("Unknown column in formula: "+k);
   return Num(Extra[k]).ToString();
  });
  if(!Regex.IsMatch(expr,@"^[0-9. ()+*/-]+$")||expr.Length>300)throw new Exception("Check pricing formula.");
  decimal price=R(Convert.ToDecimal(new DataTable().Compute(expr,""))*(100-Discount)/100);
  if(price<0)throw new Exception("Negative price");
  if(!gst)Tax=0;
  Base=inclusive?R(price*100/(100+Tax)):price;
  Due=inclusive?price:price+R(Base*Tax/100);
 }
}
public class Bill {
 public Shop Seller;
 public string No,Party,Phone,Address,Gstin,Date,Mode,Kind,Note,Payment;
 public bool Gst,Inclusive,Cancelled;
 public decimal Paid,Adjustment;
 public bool Round;
 public string DueDate="";
 public List<string> Receipts=new List<string>();
 public decimal Raw(){return Lines.Sum(x=>x.Due);}

 public List<Line> Lines=new List<Line>();
 public decimal Total(){return Raw()+Adjustment;}
 public decimal Tax(){return Lines.Sum(x=>x.Due-x.Base);}
}
class Store {
 const string lib="winsqlite3.dll";
 [DllImport(lib,CallingConvention=CallingConvention.Cdecl)] static extern int sqlite3_open16([MarshalAs(UnmanagedType.LPWStr)]string path,out IntPtr db);
 [DllImport(lib,CallingConvention=CallingConvention.Cdecl)] static extern int sqlite3_close(IntPtr db);
 [UnmanagedFunctionPointer(CallingConvention.Cdecl)] delegate int Callback(IntPtr a,int n,IntPtr values,IntPtr columns);
 [DllImport(lib,CallingConvention=CallingConvention.Cdecl)] static extern int sqlite3_exec(IntPtr db,byte[] sql,Callback cb,IntPtr arg,out IntPtr err);
 [DllImport(lib,CallingConvention=CallingConvention.Cdecl)] static extern void sqlite3_free(IntPtr err);
 public static string FileName;
 static JavaScriptSerializer js=new JavaScriptSerializer{MaxJsonLength=int.MaxValue};
 public static List<string> Run(string sql){
  IntPtr db,err;
  var result=new List<string>();
  if(sqlite3_open16(FileName,out db)!=0){sqlite3_close(db);throw new Exception("Cannot open database.");}
  try{
   Callback cb=(a,n,v,c)=>{result.Add(Marshal.PtrToStringAnsi(Marshal.ReadIntPtr(v)));return 0;};
   if(sqlite3_exec(db,Encoding.UTF8.GetBytes(sql+"\0"),cb,IntPtr.Zero,out err)!=0){
    string e=Marshal.PtrToStringAnsi(err);sqlite3_free(err);throw new Exception(e);
   }
   return result;
  }finally{sqlite3_close(db);}
 }
 public static void Init(){Run("CREATE TABLE IF NOT EXISTS docs(id TEXT PRIMARY KEY,data TEXT NOT NULL)");}
 public static void Put(string id,object obj,bool insert=false){
  string data=Convert.ToBase64String(Encoding.UTF8.GetBytes(js.Serialize(obj)));
  Run((insert?"INSERT":"INSERT OR REPLACE")+" INTO docs VALUES('"+id.Replace("'","''")+"','"+data+"')");
 }
 public static List<T> Read<T>(string prefix){
  return Run("SELECT data FROM docs WHERE id LIKE '"+prefix.Replace("'","''")+"%' ORDER BY rowid").Select(s=>js.Deserialize<T>(Encoding.UTF8.GetString(Convert.FromBase64String(s)))).ToList();
 }
}
class Paper {
 Graphics g;
 Color ink=Color.FromArgb(23,43,66), teal=Color.FromArgb(0,107,103);
 void Box(int x,int y,int w,int h,Color c){using(var b=new SolidBrush(c))g.FillRectangle(b,x,y,w,h);}
 void T(string s,int x,int y,int w,int h,float size,bool bold=false,bool right=false,bool white=false){
  if(string.IsNullOrWhiteSpace(s))return;
  using(var fmt=new StringFormat{Alignment=right?StringAlignment.Far:StringAlignment.Near,LineAlignment=StringAlignment.Center})
  using(var brush=new SolidBrush(white?Color.White:ink)){
   for(float z=size;z>=12;z--){
    using(var f=new Font("Arial",z,bold?FontStyle.Bold:FontStyle.Regular,GraphicsUnit.Pixel)){
     var m=g.MeasureString(s,f,w,fmt);
     if(m.Height<=h && m.Width<=w+1 && (!right || !Regex.IsMatch(s,@"^[0-9.,]+$") || g.MeasureString(s,f).Width<=w)){g.DrawString(s,f,brush,new RectangleF(x,y,w,h),fmt);return;}
    }
   }
   throw new Exception("Too much text for one A4 page. Shorten: "+s.Substring(0,Math.Min(36,s.Length)));
  }
 }
 public Bitmap Render(Bill b){
  var bmp=new Bitmap(2480,3508);
  try{
   using(g=Graphics.FromImage(bmp)){
    g.ScaleTransform(2,2);g.Clear(Color.White);g.TextRenderingHint=System.Drawing.Text.TextRenderingHint.AntiAliasGridFit;
    var a=b.Seller;
    teal=Styles.Accent(a.Theme);if(a.Layout=="Minimal")ink=teal;
    var hidden=a.Hidden.Split(new[]{','}).Select(x=>x.Trim()).ToList();
    Box(64,60,1112,8,teal);
    int left=64;
    if(!string.IsNullOrEmpty(a.Logo)){
     using(var ms=new MemoryStream(Convert.FromBase64String(a.Logo)))using(var logo=Image.FromStream(ms)){
      float sc=100f/Math.Max(logo.Width,logo.Height);g.DrawImage(logo,64,92,logo.Width*sc,logo.Height*sc);
     }left+=114;
    }
    T(a.Name,left,82,750-left,64,36,true);
    T(a.Address+(b.Gst&&!string.IsNullOrWhiteSpace(a.Gstin)?"   GSTIN "+a.Gstin:""),left,146,748-left,84,21);
    T(b.Cancelled?"CANCELLED":b.Kind=="Sale"?(b.Gst?"TAX INVOICE":"INVOICE"):b.Kind.ToUpperInvariant(),760,88,416,56,32,true,true);
    T(b.No+"   /   "+b.Date,750,150,426,64,22,false,true);
    Box(64,245,1112,142,Color.FromArgb(236,245,245));
    T(b.Kind=="Purchase"?"SUPPLIER":"BILL TO",84,254,560,30,17,true);
    T(b.Party,84,285,576,47,25,true);
    T(b.Phone+(b.Gst&&!string.IsNullOrWhiteSpace(b.Gstin)?"    GSTIN "+b.Gstin:""),84,335,575,40,19);
    T(b.Address,680,260,470,105,21,false,true);
    bool disc=b.Lines.Any(l=>l.Discount!=0);
    int[] widths={1112-100-164-182-(disc?96:0)-(b.Gst?98:0),100,164,disc?96:0,b.Gst?98:0,182};
    Action<string[],int,int,bool> row=(arr,y,h,head)=>{
     int x=64;
     for(int j=0;j<6;j++){
      int w=widths[j];if(w==0)continue;
      T(arr[j],x+9,y+2,w-18,h-4,head?18:21,head||j==5,j>0,head);x+=w;
     }
    };
    Box(64,410,1112,56,ink);
    row(new[]{"ITEM  /  DETAILS","QTY","RATE","DISC %","GST %","AMOUNT"},410,56,true);
    int rh=Math.Min(a.Layout=="Compact"?55:84,810/b.Lines.Count), pos=466;
    if(rh<24)throw new Exception("Maximum 33 lines on one A4 invoice. Split this bill.");
    int i=0;
    foreach(var l in b.Lines){
     if(i++%2==0)Box(64,pos,1112,rh,Color.FromArgb(244,247,250));
     string details=string.Join("   ",l.Extra.Where(k=>k.Value!=""&&!hidden.Contains(k.Key)).Select(k=>k.Key+": "+k.Value));
     row(new[]{i+". "+l.Item+(details==""?"":(rh>=48?"\n":"  ")+details),l.Qty.ToString("0.####"),l.Rate.ToString("0.00##"),l.Discount.ToString(),l.Tax.ToString(),l.Due.ToString("N2")},pos,rh,false);
     pos+=rh;
    }
    Box(64,pos,1112,2,teal);
    int y0=Math.Min(1280,pos+30);
    int noteY=y0;T("NOTES & TERMS",64,noteY,555,36,17,true);
    T((b.Inclusive&&b.Gst?"Rates include GST. ":"")+b.Note+"\n"+a.Terms,64,noteY+36,550,71,19);
    Action<string,decimal> sum=(label,v)=>{T(label,645,y0,260,40,20);T(v.ToString("N2"),905,y0,258,40,21,true,true);y0+=42;};
    sum(b.Gst?"Taxable value":"Subtotal",b.Raw()-b.Tax());
    if(b.Gst){
     if(b.Mode=="IGST")sum("IGST",b.Tax());
     else{decimal half=Line.R(b.Tax()/2);sum("CGST",half);sum("SGST",b.Tax()-half);}
    }
    if(b.Adjustment!=0)sum("Round off",b.Adjustment);
    Box(636,y0,540,60,teal);T("TOTAL   INR",647,y0,230,60,23,true,false,true);T(b.Total().ToString("N2"),877,y0,284,60,26,true,true,true);y0+=65;
    if(b.Kind!="Quotation"){sum("Paid / "+b.Payment,b.Paid);sum("Balance",b.Total()-b.Paid);}
    T(Styles.Words(b.Total()),64,noteY+109,550,56,19,true);
    T(a.Bank+(string.IsNullOrEmpty(b.DueDate)?"":"   Due "+b.DueDate),64,noteY+168,540,48,18);
    if(!b.Cancelled&&b.Kind=="Sale"&&b.Total()>b.Paid&&!string.IsNullOrWhiteSpace(a.Upi)){
     string uri="upi://pay?pa="+Uri.EscapeDataString(a.Upi)+"&pn="+Uri.EscapeDataString(a.Name)+"&am="+(b.Total()-b.Paid).ToString("0.00")+"&cu=INR";
     using(var maker=new QRCoder.QRCodeGenerator())using(var data=maker.CreateQrCode(uri,QRCoder.QRCodeGenerator.ECCLevel.M))using(var code=new QRCoder.QRCode(data))using(var qr=code.GetGraphic(8)){
      g.DrawImage(qr,64,Math.Max(1240,noteY+218),Math.Min(178,1400-noteY),Math.Min(178,1400-noteY));T("Pay by UPI: "+a.Upi,245,Math.Max(1260,noteY+220),360,88,18,true);
     }
    }
    if(!string.IsNullOrEmpty(a.Signature))using(var ms=new MemoryStream(Convert.FromBase64String(a.Signature)))using(var sig=Image.FromStream(ms)){
     float k=Math.Min(216f/sig.Width,Math.Min(76f,1616-y0)/sig.Height);g.DrawImage(sig,1170-sig.Width*k,Math.Max(1440,y0+4),sig.Width*k,sig.Height*k);
    }
    Box(64,1624,1112,2,ink);T("Authorised signatory",738,1635,438,47,18,true,true);
    T(a.Name,64,1635,670,47,18);
   }
   return bmp;
  }catch{bmp.Dispose();throw;}
 }
 public static Bitmap Receipt(Bill b,int mm){
  int w=mm*8;
  var parts=new List<KeyValuePair<string,bool>>();
  Action<string,bool> line=(v,h)=>{if(!string.IsNullOrWhiteSpace(v))parts.Add(new KeyValuePair<string,bool>(v,h));};
  line(b.Seller.Name,true);line(b.Seller.Address,false);if(b.Gst)line("GSTIN "+b.Seller.Gstin,false);
  line((b.Cancelled?"CANCELLED  ":"")+b.Kind+"  "+b.No,true);line(b.Date+"  "+b.Party+"  "+b.Phone,false);line(b.Address,false);if(b.Gst)line(b.Gstin,false);
  foreach(var l in b.Lines){
   line(l.Item,true);
   line(string.Join("  ",l.Extra.Where(x=>x.Value!=""&&!b.Seller.Hidden.Split(new[]{','}).Select(f=>f.Trim()).Contains(x.Key)).Select(x=>x.Key+" "+x.Value)),false);
   line(l.Qty+" x "+l.Rate+(l.Discount>0?"  Disc "+l.Discount+"%":"")+(b.Gst?"  GST "+l.Tax+"%":"")+"   INR "+l.Due.ToString("N2"),false);
  }
  if(b.Gst)line(b.Mode+"  "+b.Tax().ToString("N2"),false);
  if(b.Round)line("Rounding "+b.Adjustment,false);
  line("TOTAL INR "+b.Total().ToString("N2"),true);
  if(b.Kind!="Quotation")line(b.Payment+" paid "+b.Paid.ToString("N2")+"  Due "+(b.Total()-b.Paid).ToString("N2"),false);
  line(b.Note,false);line(b.Seller.Terms,false);
  using(var normal=new Font("Arial",22,FontStyle.Regular,GraphicsUnit.Pixel))using(var bold=new Font("Arial",25,FontStyle.Bold,GraphicsUnit.Pixel)){
   var heights=new List<int>();using(var temp=new Bitmap(1,1))using(var gr=Graphics.FromImage(temp))foreach(var a in parts)heights.Add(8+(int)Math.Ceiling(gr.MeasureString(a.Key,a.Value?bold:normal,w-54).Height));
   int h=heights.Sum()+52;if(h>20000)throw new Exception("Receipt too long.");
   var img=new Bitmap(w,h);int y=24,i=0;
   using(var gr=Graphics.FromImage(img)){
    gr.Clear(Color.White);
    foreach(var a in parts){var row=heights[i++];gr.DrawString(a.Key,a.Value?bold:normal,Brushes.Black,new RectangleF(26,y,w-52,row));y+=row;}
   }
   return img;
  }
 }
 public static void Export(Bitmap img,string path,int mm=210){
  using(var doc=new PdfDocument()){
   var page=doc.AddPage();if(mm>=148)page.Size=mm==148?PdfSharp.PageSize.A5:PdfSharp.PageSize.A4;
   else{page.Width=XUnit.FromMillimeter(mm);page.Height=XUnit.FromMillimeter(img.Height/8.0);}
   using(var ms=new MemoryStream()){img.Save(ms,System.Drawing.Imaging.ImageFormat.Png);ms.Position=0;using(var gfx=XGraphics.FromPdfPage(page))using(var pic=XImage.FromStream(ms))gfx.DrawImage(pic,0,0,page.Width.Point,page.Height.Point);}
   doc.Save(path);
  }
 }
}
class Program {
 [STAThread] static void Main(string[] args){
  System.Threading.Thread.CurrentThread.CurrentCulture=CultureInfo.InvariantCulture;
  bool test=args.Contains("--test");
  string dir=test?Path.Combine(Path.GetTempPath(),Guid.NewGuid().ToString()):Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),"Novacraft","NovaBill");
  Directory.CreateDirectory(dir);
  Store.FileName=Path.Combine(dir,"NovaBill.sqlite");
  bool first;
  using(var mutex=new System.Threading.Mutex(true,"Local\\NovacraftNovaBillDesktop",out first)){
   if(!first){MessageBox.Show("NovaBill is already open.");return;}
   try{
    Store.Init();
    if(test){
     Shop s=new Shop{Name="Aravali Medical Store",Address="Malviya Nagar, Jaipur   |   Sample invoice",Fields="Batch,Expiry,MRP"};
     Bill b=new Bill{Seller=s,No="INV-00001",Party="Sample customer",Phone="00000 00000",Address="Jaipur, Rajasthan",Date="18 Dec 2026",Gst=true,Mode="Local",Kind="Sale",Payment="Cash",Paid=100};
     foreach(var name in new[]{"First aid kit","Cotton roll","Digital thermometer"}){
      Line l=new Line{Item=name,Qty=2,Rate=150,Tax=5,Discount=10,Extra={{"Batch","MB12"},{"Expiry","2028-09"},{"MRP","180"}}};
      l.Calculate(s.Formula,true,false);b.Lines.Add(l);
     }
     Store.Put("S"+s.Id,s);Store.Put("B"+s.Id+"1",b,true);
     b=Store.Read<Bill>("B")[0];
     if(b.Total()!=850.50m)throw new Exception("Total failed");
     using(var bmp=new Paper().Render(b))Paper.Export(bmp,"NovaBill-Sample.pdf");
     Console.WriteLine("PDF and SQLite OK");
     var jewel=new Line{Item="Ring",Qty=1,Rate=100,Tax=10,Extra={{"Net","2.5"},{"Making","25"}}};
     jewel.Calculate("Net * Rate + Making",true,true);
     if(jewel.Base!=250 || jewel.Due!=275)throw new Exception("Inclusive");
     jewel.Calculate("Net * Rate + Making",false,false);
     if(jewel.Base!=275 || jewel.Tax!=0)throw new Exception("No tax");
     while(b.Lines.Count<33)b.Lines.Add(new Line{Item="Small item",Qty=1});
     using(var bmp=new Paper().Render(b))Console.WriteLine("33 rows OK");
     b.Lines.Add(jewel);try{using(var bmp=new Paper().Render(b)){}throw new Exception("Overflow not caught");}catch(Exception e){if(!e.Message.Contains("33 lines"))throw;}
    }
    Application.EnableVisualStyles();Application.SetCompatibleTextRenderingDefault(false);
    if(test){
     string seeded=Store.FileName;
     Store.FileName=Path.Combine(dir,"first-start.sqlite");
     Store.Init();
     using(var empty=new MainWindow()){empty.Show();Application.DoEvents();empty.CheckFirstStart();}
     Store.FileName=seeded;
    }
    var f=new MainWindow();
    if(test){f.Show();Application.DoEvents();f.Check();Console.WriteLine("UI OK");f.Dispose();return;}
    Application.Run(f);
   }catch(Exception e){if(test)throw;MessageBox.Show(e.Message,"NovaBill");}
  }
 }
}
partial class MainWindow:Form {
 static Color navy=Color.FromArgb(20,42,63), mint=Color.FromArgb(0,112,104);
 static Dictionary<string,string> templates=new Dictionary<string,string>{
 {"General","Unit"},{"Medical","Batch,Expiry,MRP,Packing,HSN"},{"Jewellery","Purity,Gross,Net,Making,HSN"},{"Mobile","Brand,Model,IMEI,Warranty,HSN"},{"Grocery","Barcode,Unit,MRP"},{"Garment","Size,Colour,Brand,Article"},{"Hardware","Length,Unit,Weight"},{"Electronics","Serial,Warranty,Model"},{"Restaurant","Table,Portion"},{"Automobile","Vehicle,Part,Labour"},{"Services","Duration,SAC"},{"Wholesale","Boxes,Pack,Unit"},{"Furniture","Material,Size"},{"Footwear","Size,Brand"},{"Optical","Lens,Frame"},{"Books","ISBN,Author"},{"Stationery","Unit,Pack"},{"Dairy","Litres,Fat"},{"Textiles","Metres,Colour"},{"Construction","Site,Unit"},{"Repair","Serial,Fault,Service"},{"Custom",""}};
 Shop shop;List<Shop> shops;List<Bill> bills;List<Bill> shown;
 ComboBox company,type,kind,mode,pay;
 TextBox name,address,taxid,prefix,terms,fields,formula,party,phone,buyerAddr,buyerGST,paid,note,search;
 CheckBox gst,inc;DateTimePicker date;
 DataGridView grid,history,stock;
 Label summary,stats;
 TabControl tabs=new TabControl{Dock=DockStyle.Fill,Padding=new Point(20,10)};
 DateTimePicker from,to;bool busy;string logo;string[] keys;
 static void Tell(string s){MessageBox.Show(s,"NovaBill Universal");}
 static bool Yes(string s){return MessageBox.Show(s,"NovaBill",MessageBoxButtons.YesNo)==DialogResult.Yes;}
 static void Guard(Action a){try{a();}catch(Exception e){Tell(e.Message);}}
 static FlowLayoutPanel Bar(Control p,int h,DockStyle dock=DockStyle.Top){
  var bar=new FlowLayoutPanel{Dock=dock,Height=h,Padding=new Padding(8,6,4,0),WrapContents=false,AutoScroll=true,BackColor=Color.White};
  p.Controls.Add(bar);return bar;
 }
 static Label LabelAt(Control p,string text,int width){
  var l=new Label{Text=text,Width=width,Height=34,TextAlign=ContentAlignment.MiddleLeft,ForeColor=navy};p.Controls.Add(l);return l;
 }
 static Button Btn(Control p,string text,Action a,int w=120,bool primary=false){
  var bt=new Button{Text=text,Width=w,Height=35,FlatStyle=FlatStyle.Flat,BackColor=primary?mint:navy,ForeColor=Color.White,Cursor=Cursors.Hand};
  bt.FlatAppearance.BorderSize=0;bt.Click+=(s,e)=>Guard(a);p.Controls.Add(bt);return bt;
 }
 static T Field<T>(Control p,string title,T input,int width)where T:Control{
  var box=new Panel{Width=width,Height=58};
  var l=LabelAt(box,title,width);l.Height=23;l.Font=new Font("Segoe UI",9);
  input.SetBounds(0,25,width,29);box.Controls.Add(input);p.Controls.Add(box);return input;
 }
 static TextBox Txt(Control p,string t,int w){return Field(p,t,new TextBox(),w);}
 static ComboBox Pick(Control p,string title,int w,params string[] data){
  var c=Field(p,title,new ComboBox{DropDownStyle=ComboBoxStyle.DropDownList},w);
  c.Items.AddRange(data);if(data.Length>0)c.SelectedIndex=0;return c;
 }
 static DataGridView Table(Control p,bool locked){
  var d=new DataGridView{Dock=DockStyle.Fill,AllowUserToAddRows=!locked,ReadOnly=locked,RowHeadersWidth=38,BorderStyle=BorderStyle.None,BackgroundColor=Color.White,AutoSizeColumnsMode=DataGridViewAutoSizeColumnsMode.Fill,EnableHeadersVisualStyles=false,ColumnHeadersHeight=40,SelectionMode=locked?DataGridViewSelectionMode.FullRowSelect:DataGridViewSelectionMode.CellSelect,MultiSelect=false,AllowUserToDeleteRows=!locked,GridColor=Color.FromArgb(220,229,234)};
  d.RowTemplate.Height=34;d.ColumnHeadersDefaultCellStyle.BackColor=navy;d.ColumnHeadersDefaultCellStyle.ForeColor=Color.White;
  d.DefaultCellStyle.SelectionBackColor=mint;d.AlternatingRowsDefaultCellStyle.BackColor=Color.FromArgb(242,248,249);
  p.Controls.Add(d);return d;
 }
 TabPage Page(string t){var p=new TabPage(t){BackColor=Color.White,Padding=new Padding(10),AutoScroll=true};tabs.TabPages.Add(p);return p;}
 public MainWindow(){
  Text="NovaBill Universal 2.0.0   |   Novacraft Technology";Font=new Font("Segoe UI",10);ForeColor=navy;BackColor=Color.White;
  MinimumSize=new Size(1000,660);Size=new Size(1280,800);WindowState=FormWindowState.Maximized;
  Controls.Add(tabs);
  var top=Bar(this,77);top.BackColor=navy;
  var title=LabelAt(top,"   NovaBill  /  Universal",340);title.Font=new Font("Segoe UI",18,FontStyle.Bold);title.ForeColor=Color.White;title.Height=56;
  company=Pick(top,"Business",300);company.Parent.Controls[0].ForeColor=Color.White;
  company.SelectedIndexChanged+=(s,e)=>{if(!busy&&company.SelectedIndex>=0){if(!Discard()){busy=true;company.SelectedIndex=shops.IndexOf(shop);busy=false;return;}LoadShop(shops[company.SelectedIndex]);}};
  Btn(top,"+ Business",()=>{if(Discard())LoadShop(new Shop());},135,true);
  Btn(top,"Backup",Backup,110);Btn(top,"Restore",Restore,110);
  var edit=Page("New bill");var records=Page("History  &  dues");var inventory=Page("Stock");var settings=Page("Business  &  columns");
  grid=Table(edit,false);grid.AllowUserToOrderColumns=true;
  var pricing=Bar(edit,77);
  gst=new CheckBox{Text="GST",Width=70,Height=52};inc=new CheckBox{Text="Inclusive",Width=100,Height=52};
  pricing.Controls.Add(gst);pricing.Controls.Add(inc);mode=Pick(pricing,"Tax split",155,"CGST + SGST","IGST");
  buyerGST=Txt(pricing,"Buyer GSTIN",174);pay=Pick(pricing,"Payment",116,"Cash","UPI","Card","Bank","Credit");paid=Txt(pricing,"Paid (blank = full)",145);note=Txt(pricing,"Notes / reference",232);
  var who=Bar(edit,78);kind=Pick(who,"Document",135,"Sale","Quotation","Purchase","Sale return","Purchase return");
  date=Field(who,"Bill date",new DateTimePicker{Format=DateTimePickerFormat.Custom,CustomFormat="dd MMM yyyy"},155);
  party=Txt(who,"Customer / supplier",216);phone=Txt(who,"Mobile",142);buyerAddr=Txt(who,"Address / place of supply",360);
  var bottom=Bar(edit,60,DockStyle.Bottom);
  Btn(bottom,"+ Row",()=>{grid.EndEdit();grid.CurrentCell=grid.Rows[grid.NewRowIndex].Cells[0];grid.BeginEdit(true);},90);
  Btn(bottom,"Remove row",()=>{if(grid.CurrentRow!=null&&!grid.CurrentRow.IsNewRow)grid.Rows.Remove(grid.CurrentRow);Recalc();},125);
  Btn(bottom,"Hold",Hold,76);Btn(bottom,"Resume",Resume,94);Btn(bottom,"Clear",()=>{if(Discard()){DeleteDraft();Clear();}},83);
  Btn(bottom,"Preview",()=>Preview(Draft()),113);
  Btn(bottom,"Save bill  F8",Save,139,true);
  var totals=Bar(edit,56,DockStyle.Bottom);totals.BackColor=navy;summary=LabelAt(totals,"",720);summary.ForeColor=Color.White;summary.Font=new Font("Segoe UI",14,FontStyle.Bold);
  grid.DefaultValuesNeeded+=(s,e)=>{foreach(string k in new[]{"Qty","Discount","GST"})e.Row.Cells[k].Value=k=="Qty"?"1":"0";};
  grid.CellEndEdit+=(s,e)=>Recalc();grid.RowsRemoved+=(s,e)=>Recalc();
  gst.CheckedChanged+=(s,e)=>Toggle();inc.CheckedChanged+=(s,e)=>Recalc();paid.TextChanged+=(s,e)=>Recalc();pay.SelectedIndexChanged+=(s,e)=>Recalc();
  history=Table(records,true);
  foreach(string k in "Number|Date|Type|Party|Mobile|Total|Paid|Balance|Status".Split(new char[] { '|' }, StringSplitOptions.None))history.Columns.Add(k,k);
  history.CellDoubleClick+=(s,e)=>{if(e.RowIndex>=0)Guard(()=>Preview(Selected()));};
  kind.SelectedIndexChanged+=(s,e)=>Recalc();var period=Bar(records,53);
  LabelAt(period,"From",58);from=new DateTimePicker{Width=170,ShowCheckBox=true,Format=DateTimePickerFormat.Short,Checked=false};period.Controls.Add(from);
  LabelAt(period,"Through",73);to=new DateTimePicker{Width=170,ShowCheckBox=true,Format=DateTimePickerFormat.Short,Checked=false};period.Controls.Add(to);
  from.ValueChanged+=(s,e)=>RefreshBooks();to.ValueChanged+=(s,e)=>RefreshBooks();
  Btn(period,"Today",()=>{from.Value=to.Value=DateTime.Today;from.Checked=to.Checked=true;RefreshBooks();},96);
  Btn(period,"All dates",()=>{from.Checked=to.Checked=false;RefreshBooks();},100);
  Btn(period,"GST summary",TaxReport,143,true);
  var tools=Bar(records,80);search=Txt(tools,"Search party, number, mobile, date or type",324);search.TextChanged+=(s,e)=>RefreshBooks();
  Btn(tools,"Open / Print",()=>Preview(Selected()),130,true);
  Btn(tools,"Record payment",Receive,155);Btn(tools,"Copy to new bill",CopyBill,155);
  Btn(tools,"Cancel entry",()=>{var b=Selected();if(editing!=null)throw new Exception("Finish editing first.");if(!b.Cancelled&&Yes("Cancel "+b.No+" and reverse stock?")){b.Cancelled=true;UpdateBill(b);}},132);
  Btn(tools,"Export CSV",()=>Csv(history));
  stats=LabelAt(Bar(records,57,DockStyle.Bottom),"",1150);
  stock=Table(inventory,true);foreach(string k in "Item|Batch / IMEI / Serial|In|Out|Balance|Last rate|Expiry".Split(new char[] { '|' }, StringSplitOptions.None))stock.Columns.Add(k,k);
  var st=Bar(inventory,59);Btn(st,"Add purchase",()=>{if(Discard()){Clear();kind.SelectedIndex=2;tabs.SelectedIndex=0;}},150,true);
  Btn(st,"Add to bill",AddStock);Btn(st,"Export CSV",()=>Csv(stock));LabelAt(st,"Purchase adds stock. Sales deduct it. Red indicates zero or negative stock.",650);
  var form=new FlowLayoutPanel{Dock=DockStyle.Fill,FlowDirection=FlowDirection.TopDown,WrapContents=false,AutoScroll=true,Padding=new Padding(12)};
  settings.Controls.Add(form);
  var r=Bar(form,78);r.Dock=DockStyle.None;r.Width=935;
  name=Txt(r,"Business name",330);taxid=Txt(r,"GSTIN",205);prefix=Txt(r,"Invoice prefix",134);type=Pick(r,"Business template",198,templates.Keys.ToArray());
  address=Txt(form,"Business address and contact",875);
  fields=Txt(form,"Extra columns in display order, separated by commas. Use English letters, digits and underscores.",875);
  formula=Txt(form,"Line price before discount and tax. Use Qty, Rate and numeric extra columns with + - * / ( )",875);
  terms=Txt(form,"Printed terms / bank details",875);
  type.SelectedIndexChanged+=(s,e)=>{if(!busy){fields.Text=templates[type.Text];formula.Text=type.Text=="Jewellery"?"Net * Rate + Making":"Qty * Rate";}};
  var actions=Bar(form,60);actions.Dock=DockStyle.None;actions.Width=900;
  Btn(actions,"Save business",Apply,168,true);Btn(actions,"Choose logo",PickLogo,143);Btn(actions,"Remove logo",()=>{logo="";Tell("Save business to apply.");},145);
  LabelAt(form,"Changing template resets extra columns and formula. Saved invoices keep their original layout.",900);
  LabelAt(form,"Local data    "+Store.FileName,900);
  SetupPro(edit,records,form,totals,bottom);KeyPreview=true;KeyDown+=(s,e)=>{if(e.KeyCode==Keys.F8&&tabs.SelectedIndex==0){e.Handled=true;Guard(Save);}};
  FormClosing+=(s,e)=>{if(!Discard())e.Cancel=true;else Guard(()=>Snapshot("close"));};
  Guard(()=>Snapshot("daily"));Reload(null);
 }
 bool Discard(){return grid.Rows.Cast<DataGridViewRow>().All(x=>x.IsNewRow||Blank(x))&&party.Text==""||Yes("Discard the current unsaved bill?");}
 void Reload(string id){
  shops=Store.Read<Shop>("S");busy=true;company.Items.Clear();foreach(var s in shops)company.Items.Add(s.Name);busy=false;
  LoadShop(shops.Find(x=>x.Id==id)??shops.FirstOrDefault()??new Shop());
 }
 void LoadShop(Shop s){
  busy=true;shop=s;company.SelectedIndex=shops.IndexOf(s);LoadOptions(s);name.Text=s.Name;address.Text=s.Address;taxid.Text=s.Gstin;prefix.Text=s.Prefix;type.SelectedItem=s.Type;fields.Text=s.Fields;formula.Text=s.Formula;terms.Text=s.Terms;logo=s.Logo;
  keys=KeysFor(s.Fields);grid.Columns.Clear();
  foreach(string k in new[]{"Item"}.Concat(keys).Concat(new[]{"Qty","Rate","Discount","GST","Amount"})){
   var c=grid.Columns[grid.Columns.Add(k,k=="Discount"?"Disc %":k=="GST"?"GST %":k)];
   c.MinimumWidth=k=="Item"?175:k=="Amount"?112:87;c.FillWeight=k=="Item"?210:100;c.SortMode=DataGridViewColumnSortMode.NotSortable;c.ReadOnly=k=="Amount";
  }
  bills=Store.Read<Bill>("B"+s.Id);busy=false;Clear();RefreshBooks();tabs.SelectedIndex=s.Name==""?3:4;
 }
 string[] KeysFor(string spec){
  var a=spec.Split(new char[] { ',' }, StringSplitOptions.None).Select(k=>k.Trim()).Where(k=>k!="").ToArray();
  if(a.Any(k=>!Regex.IsMatch(k,"^[A-Za-z_][A-Za-z_0-9]{0,23}$"))||a.Concat(new[]{"Item","Qty","Rate","GST","Discount","Amount"}).Distinct(StringComparer.OrdinalIgnoreCase).Count()!=a.Length+6||a.Length>24)throw new Exception("Use unique field names (up to 24). Avoid reserved columns.");
  return a;
 }
 void PickLogo(){
  using(var d=new OpenFileDialog{Filter="Image|*.png;*.jpg;*.jpeg"})if(d.ShowDialog()==DialogResult.OK){
   using(var img=Image.FromFile(d.FileName))using(var ms=new MemoryStream()){
    double f=Math.Min(1,320.0/Math.Max(img.Width,img.Height));
    using(var resized=new Bitmap(img,Math.Max(1,(int)(img.Width*f)),Math.Max(1,(int)(img.Height*f))))resized.Save(ms,System.Drawing.Imaging.ImageFormat.Png);
    logo=Convert.ToBase64String(ms.ToArray());Tell("Logo selected. Save business to apply.");
   }
  }
 }
 void Apply(){
  if(name.Text.Trim()==""||!Regex.IsMatch(prefix.Text,"^[A-Za-z0-9-]{1,12}$"))throw new Exception("Enter name and short prefix.");
  KeysFor(fields.Text);if(!Discard())return;
  if(string.IsNullOrWhiteSpace(formula.Text))throw new Exception("Enter a line price formula.");
  var next=new Shop{Id=shop.Id,Name=name.Text.Trim(),Address=address.Text,Gstin=taxid.Text,Prefix=prefix.Text,Type=type.Text,Fields=fields.Text,Formula=formula.Text,Terms=terms.Text,Logo=logo};
  SaveOptions(next);Store.Put("S"+next.Id,next);Reload(next.Id);
 }
 void Clear(){
  busy=true;round.Checked=due.Checked=false;editing=null;grid.Rows.Clear();party.Text=phone.Text=buyerAddr.Text=buyerGST.Text=paid.Text=note.Text="";kind.SelectedIndex=0;date.Value=DateTime.Today;pay.SelectedIndex=0;gst.Checked=inc.Checked=false;busy=false;Toggle();
 }
 void Toggle(){if(busy)return;grid.Columns["GST"].Visible=inc.Enabled=mode.Enabled=buyerGST.Enabled=gst.Checked;Recalc();}
 static string Cell(DataGridViewRow r,string key){return Convert.ToString(r.Cells[key].Value).Trim();}
 Bill Draft(bool commit=true){
  if(commit)grid.EndEdit();
  if(shop.Name=="")throw new Exception("Save your business first.");
  var b=new Bill{Seller=shop,Party=party.Text.Trim()==""?"Walk-in":party.Text.Trim(),Phone=phone.Text,Address=buyerAddr.Text,Gstin=buyerGST.Text,Kind=kind.Text,Payment=pay.Text,Date=date.Value.ToString("dd MMM yyyy"),No=shop.Prefix+"-"+(bills.Count+1).ToString("00000"),Note=note.Text,Gst=gst.Checked,Inclusive=gst.Checked&&inc.Checked,Mode=mode.Text};
  foreach(DataGridViewRow r in grid.Rows){
   if(r.IsNewRow)continue;
   r.DefaultCellStyle.BackColor=Color.Empty;
   foreach(DataGridViewCell c in r.Cells){c.Style.BackColor=Color.Empty;c.ErrorText="";}
   r.Cells["Amount"].Value=null;
   if(Blank(r))continue;
   if(Cell(r,"Item")=="")throw Bad(r,"Item","Enter an item name");
   if(Number(r,"Qty")<=0)throw Bad(r,"Qty","Enter quantity above zero");
   foreach(var key in keys)if(Regex.IsMatch(shop.Formula,@"\b"+Regex.Escape(key)+@"\b"))Number(r,key);
   if(Number(r,"Discount",true)>100)throw Bad(r,"Discount","Maximum 100%");
   if(b.Gst&&Number(r,"GST",true)>100)throw Bad(r,"GST","Maximum 100%");
   var l=new Line{Item=Cell(r,"Item"),Qty=Line.Num(Cell(r,"Qty")),Rate=Number(r,"Rate"),Discount=Line.Num(Cell(r,"Discount")==""?"0":Cell(r,"Discount")),Tax=b.Gst?Line.Num(Cell(r,"GST")==""?"0":Cell(r,"GST")):0};
   foreach(var k in keys)l.Extra[k]=Cell(r,k);
   l.Calculate(shop.Formula,b.Gst,b.Inclusive);r.Cells["Amount"].Value=l.Due.ToString("N2");b.Lines.Add(l);
  }
  if(b.Lines.Count==0)throw new Exception("Enter an item to begin.");
  b.Round=round.Checked;b.Adjustment=b.Round?decimal.Round(b.Raw(),0,MidpointRounding.AwayFromZero)-b.Raw():0;
  if(due.Checked)b.DueDate=due.Value.ToString("dd MMM yyyy");
  if(editing!=null){if(editing.Cancelled)throw new Exception("Bill cancelled. Clear this edit.");b.No=editing.No;b.Receipts=editing.Receipts;}
  b.Paid=b.Kind=="Quotation"?0:paid.Text==""?(pay.Text=="Credit"?0:b.Total()):Line.R(Line.Num(paid.Text));
  if(b.Paid>b.Total())throw new Exception("Paid amount exceeds total.");
  return b;
 }
 void Recalc(){
  if(busy)return;
  try{Bill b=Draft(false);summary.ForeColor=Color.White;summary.Text=(editing==null?"  ":"Edit "+editing.No+"   ")+"Total   INR "+b.Total().ToString("N2")+(b.Gst?"    GST "+b.Tax().ToString("N2"):"")+(b.Kind=="Quotation"?"":"    Due "+(b.Total()-b.Paid).ToString("N2"));}
  catch(Exception e){summary.ForeColor=Color.PeachPuff;summary.Text=e.Message;}
 }
 void Save(){
  var b=Draft();
  if(b.Gst&&string.IsNullOrWhiteSpace(shop.Gstin))throw new Exception("Enter your GSTIN in Business & columns first.");
  using(var img=new Paper().Render(b)){}
  if(editing!=null){
   if(b.Kind!=editing.Kind)throw new Exception("Keep the original document type when editing.");
   if(!Yes("Replace "+b.No+"? A copy of the old bill will be kept in Revisions."))return;
   Store.Put("V"+shop.Id+DateTime.UtcNow.Ticks,editing);UpdateBill(b);
  }else{Store.Put("B"+shop.Id+b.No,b,true);bills.Add(b);}
  DeleteDraft();Clear();RefreshBooks();Preview(b);
 }
 void Hold(){
  var b=Draft();
  if(editing!=null)throw new Exception("Finish editing before holding a bill.");
  Store.Put("H"+shop.Id+DateTime.UtcNow.Ticks,b,true);DeleteDraft();Clear();Tell("Held. Use Resume to choose a bill.");
 }
 void Resume(){
  SelectDraft();
 }
 void Preview(Bill b){
  using(var img=new Paper().Render(b))using(var f=new Form{Text=b.No+"   /   "+b.Party,Size=new Size(850,850),StartPosition=FormStartPosition.CenterParent,Font=Font,MinimizeBox=false}){
   var p=new Panel{Dock=DockStyle.Fill,AutoScroll=true,BackColor=Color.SlateGray};f.Controls.Add(p);
   var pic=new PictureBox{Image=img,Dock=DockStyle.Fill,SizeMode=PictureBoxSizeMode.Zoom};p.Controls.Add(pic);
   var bar=Bar(f,60);
   var size=new ComboBox{Width=116,DropDownStyle=ComboBoxStyle.DropDownList};size.Items.AddRange(new[]{"A4","A5","80 mm","58 mm"});size.SelectedIndex=0;bar.Controls.Add(size);
   int mm=210;Bitmap active=img;
   size.SelectedIndexChanged+=(ss,ee)=>Guard(()=>{
    int width=new[]{210,148,80,58}[size.SelectedIndex];
    Bitmap next=width>=148?img:Paper.Receipt(b,width);
    pic.Image=next;pic.Dock=DockStyle.Fill;if(active!=img)active.Dispose();active=next;mm=width;
   });
   Btn(bar,"Save PDF",()=>{
    using(var dlg=new SaveFileDialog{FileName=b.No+".pdf",Filter="PDF|*.pdf"})if(dlg.ShowDialog()==DialogResult.OK)Paper.Export(active,dlg.FileName,mm);
   },135,true);
   Btn(bar,"Print",()=>{
    using(var doc=new PrintDocument{DocumentName=b.No})using(var dlg=new PrintDialog{Document=doc,UseEXDialog=true}){
     if(dlg.ShowDialog()!=DialogResult.OK)return;
     var a4=doc.PrinterSettings.PaperSizes.Cast<PaperSize>().FirstOrDefault(x=>x.Kind==(mm==148?PaperKind.A5:PaperKind.A4));
     if(mm<148)doc.DefaultPageSettings.PaperSize=new PaperSize("Roll "+mm,(int)Math.Ceiling(mm/0.254),(int)Math.Ceiling(active.Height/8.0/0.254));
     else if(a4!=null)doc.DefaultPageSettings.PaperSize=a4;
     doc.DefaultPageSettings.Landscape=false;
     doc.PrintPage+=(s,e)=>{
      var area=e.PageSettings.PrintableArea;
      float scale=Math.Min(area.Width/active.Width,area.Height/active.Height);
      float w=active.Width*scale,h=active.Height*scale;
      e.Graphics.DrawImage(active,(area.Width-w)/2,(area.Height-h)/2,w,h);e.HasMorePages=false;
     };
     doc.Print();
    }
   },120);
   Btn(bar,"Zoom / Fit",()=>{if(pic.Dock==DockStyle.Fill){pic.Dock=DockStyle.None;pic.Size=mm<148?active.Size:new Size(992,1403);}else{p.AutoScrollPosition=Point.Empty;pic.Dock=DockStyle.Fill;}});
   Btn(bar,"Close",()=>f.Close(),100);
   f.ShowDialog(this);pic.Image=null;if(active!=img)active.Dispose();
  }
 }
 Bill Selected(){if(history.CurrentRow==null)throw new Exception("Select an entry.");return shown[history.CurrentRow.Index];}
 void UpdateBill(Bill b){try{Store.Put("B"+shop.Id+b.No,b);}finally{bills=Store.Read<Bill>("B"+shop.Id);RefreshBooks();}}
 void Receive(){
  var b=Selected();if(editing!=null)throw new Exception("Finish your edit before recording a payment.");if(b.Cancelled||b.Kind=="Quotation"||b.Total()<=b.Paid)throw new Exception("No outstanding balance.");
  using(var f=new Form{Text="Payment   /   "+b.No,Size=new Size(410,210),StartPosition=FormStartPosition.CenterParent,Font=Font}){
   var bar=Bar(f,85);var val=Txt(bar,"Amount",170);var m=Pick(bar,"Method",165,"Cash","UPI","Bank","Card");
   Btn(Bar(f,60,DockStyle.Bottom),"Record",()=>{
    decimal amount=Line.R(Line.Num(val.Text));if(amount<=0||b.Paid+amount>b.Total())throw new Exception("Enter an amount within balance.");
    b.Payment=b.Paid==0?m.Text:"Mixed";b.Receipts.Add(DateTime.Now.ToString("dd MMM yyyy HH:mm")+"   "+m.Text+"   INR "+amount.ToString("N2"));b.Paid+=amount;UpdateBill(b);f.Close();
   });f.ShowDialog();
  }
 }
 void Fill(Line l){
  var r=grid.Rows[grid.Rows.Add()];r.Cells["Item"].Value=l.Item;r.Cells["Qty"].Value=l.Qty;r.Cells["Rate"].Value=l.Rate;r.Cells["GST"].Value=l.Tax;r.Cells["Discount"].Value=l.Discount;
  foreach(var k in keys)if(l.Extra.ContainsKey(k))r.Cells[k].Value=l.Extra[k];
 }
 void CopyBill(){
  var b=Selected();if(!Discard())return;
  if((b.Seller.Fields!=shop.Fields||b.Seller.Formula!=shop.Formula)&&!Yes("Current columns or formula differ. Check all copied values and prices. Continue?"))return;
  Clear();party.Text=b.Party;buyerGST.Text=b.Gstin;phone.Text=b.Phone;buyerAddr.Text=b.Address;gst.Checked=b.Gst;inc.Checked=b.Inclusive;mode.SelectedItem=b.Mode;note.Text="Ref "+b.No;
  foreach(var l in b.Lines)Fill(l);tabs.SelectedIndex=0;Recalc();
 }
 static string E(Line l,string k){return l.Extra.ContainsKey(k)?l.Extra[k]:"";}
 void AddStock(){
  var row=stock.CurrentRow;if(row==null)return;var l=(Line)row.Tag;Fill(l);var r=grid.Rows[grid.Rows.Count-2];r.Cells["Qty"].Value=1;r.Cells["Discount"].Value=0;tabs.SelectedIndex=0;Recalc();
 }
 void TaxReport(){
  using(var f=new Form{Size=new Size(970,530),StartPosition=FormStartPosition.CenterParent,Font=Font,Text="GST summary / filtered history / returns shown separately"}){
   var t=Table(f,true);
   foreach(string k in "Document|Tax mode|GST %|Taxable|GST|Total".Split(new char[] { '|' }, StringSplitOptions.None))t.Columns.Add(k,k);
   var rows=from b in shown where !b.Cancelled&&b.Gst&&b.Kind!="Quotation" from l in b.Lines group l by new{b.Kind,b.Mode,l.Tax} into a select a;
   foreach(var a in rows)t.Rows.Add(a.Key.Kind,a.Key.Mode,a.Key.Tax,a.Sum(l=>l.Base),a.Sum(l=>l.Due-l.Base),a.Sum(l=>l.Due));
   Btn(Bar(f,60,DockStyle.Bottom),"Export CSV",()=>Csv(t));f.ShowDialog(this);
  }
 }
 void RefreshBooks(){
  if(busy)return;
  shown=bills.Where(b=>{
   var dt=DateTime.ParseExact(b.Date,"dd MMM yyyy",CultureInfo.InvariantCulture);
   return (!from.Checked||dt>=from.Value.Date)&&(!to.Checked||dt<=to.Value.Date);
  }).Where(b=>(b.No+" "+b.Party+" "+b.Phone+" "+b.Kind+" "+b.Date).IndexOf(search.Text,StringComparison.OrdinalIgnoreCase)>=0).Reverse().ToList();
  history.Rows.Clear();RefreshPro();
  foreach(var b in shown)history.Rows.Add(b.No,b.Date,b.Kind,b.Party,b.Phone,b.Total().ToString("N2"),b.Paid.ToString("N2"),b.Cancelled||b.Kind=="Quotation"?"-":(b.Total()-b.Paid).ToString("N2"),b.Cancelled?"Cancelled":b.Kind=="Quotation"?"Quote":b.Total()==b.Paid?"Paid":"Open");
  var sales=shown.Where(b=>!b.Cancelled&&b.Kind=="Sale");
  stats.Text=string.Format("{0} records      Sales  {1:N2}      Sales GST  {2:N2}      Receivable on sales  {3:N2}      Returns  {4:N2}      Purchases  {5:N2}",shown.Count,sales.Sum(b=>b.Total()),sales.Sum(b=>b.Tax()),sales.Sum(b=>b.Total()-b.Paid),shown.Where(b=>!b.Cancelled&&b.Kind=="Sale return").Sum(b=>b.Total()),shown.Where(b=>!b.Cancelled&&b.Kind=="Purchase").Sum(b=>b.Total()));
  stock.Rows.Clear();
  var items=from b in bills where !b.Cancelled&&b.Kind!="Quotation" from l in b.Lines select new{l,In=b.Kind=="Purchase"||b.Kind=="Sale return",code=string.Join(" ",new[]{E(l,"Batch"),E(l,"IMEI"),E(l,"Serial"),E(l,"Barcode"),E(l,"Size"),E(l,"Colour")}).Trim()};
  foreach(var group in items.GroupBy(x=>new{item=x.l.Item.ToUpperInvariant(),x.code})){
   var last=group.Last().l;decimal a=group.Where(x=>x.In).Sum(x=>x.l.Qty),o=group.Where(x=>!x.In).Sum(x=>x.l.Qty);
   var r=stock.Rows[stock.Rows.Add(last.Item,group.Key.code,a,o,a-o,last.Rate,E(last,"Expiry"))];r.Tag=last;if(a-o<=shop.Low)r.DefaultCellStyle.ForeColor=Color.Firebrick;
   DateTime exp;var raw=E(last,"Expiry");
   if(DateTime.TryParseExact(raw,new[]{"yyyy-MM","MM/yyyy","yyyy-MM-dd","dd/MM/yyyy"},CultureInfo.InvariantCulture,DateTimeStyles.None,out exp)){
    if(raw.Length==7)exp=exp.AddMonths(1).AddDays(-1);
    if(exp<=DateTime.Today.AddDays(60)){r.Cells[6].Style.BackColor=exp<DateTime.Today?Color.LightPink:Color.Moccasin;r.Cells[6].ToolTipText=exp<DateTime.Today?"Expired":"Expires within 60 days";}
   }
  }
 }
 static string Quote(object value){
  string s=Convert.ToString(value);if(Regex.IsMatch(s,@"^\s*[=+@-]"))s="'"+s;
  return "\""+s.Replace("\"","\"\"")+"\"";
 }
 void Csv(DataGridView t){
  using(var d=new SaveFileDialog{Filter="CSV|*.csv"})if(d.ShowDialog()==DialogResult.OK)using(var w=new StreamWriter(d.FileName,false,Encoding.UTF8)){
   w.WriteLine(string.Join(",",t.Columns.Cast<DataGridViewColumn>().Select(c=>Quote(c.HeaderText))));
   foreach(DataGridViewRow r in t.Rows)w.WriteLine(string.Join(",",r.Cells.Cast<DataGridViewCell>().Select(c=>Quote(c.Value))));
  }
 }
 void Backup(){
  using(var d=new SaveFileDialog{Filter="SQLite|*.sqlite",FileName="NovaBill-"+DateTime.Now.ToString("yyyyMMdd-HHmm")+".sqlite"})if(d.ShowDialog()==DialogResult.OK){File.Copy(Store.FileName,d.FileName,true);Tell("All saved businesses backed up.");}
 }
 void Restore(){
  using(var d=new OpenFileDialog{Filter="SQLite|*.sqlite"})if(d.ShowDialog()==DialogResult.OK&&Yes("Replace all companies and unsaved work? A safety copy will be kept beside your current database.")){
   string file=Store.FileName,backup=file+"."+DateTime.Now.Ticks+".sqlite";
   File.Copy(file,backup);
   try{
    File.Copy(d.FileName,file,true);
    if(Store.Run("PRAGMA integrity_check").First()!="ok"||Store.Read<Shop>("S").Count==0)throw new Exception("Invalid or empty backup.");
    Store.Read<Bill>("B");Reload(null);
   }catch{File.Copy(backup,file,true);Reload(null);throw;}
   Tell("Restored. Prior data saved in "+backup);
  }
 }
 public void CheckFirstStart(){
  if(tabs.SelectedIndex!=3||shops.Count!=0||!grid.Columns.Contains("Unit"))throw new Exception("Clean start failed");
  name.Text="First Pharmacy";type.SelectedItem="Medical";Apply();
  if(!grid.Columns.Contains("Expiry")||!grid.Columns.Contains("Batch")||tabs.SelectedIndex!=4)throw new Exception("New pharmacy failed");
  Console.WriteLine("First launch and medical setup OK");
 }
 public void Check(){
  gst.Checked=true;Fill(bills[0].Lines[0]);Recalc();
  grid.Rows.Add();grid.Rows.Add();
  if(Draft().Total()!=283.50m||history.Rows.Count!=1||stock.Rows.Count!=3)throw new Exception("Grid test failed.");
  CheckPro();Clear();if(grid.Columns["GST"].Visible)throw new Exception("GST visibility");
  foreach(string k in templates.Keys){type.SelectedItem=k;KeysFor(fields.Text);}
  LoadShop(new Shop());name.Text="Test Jewels";type.SelectedItem="Jewellery";Apply();
  Fill(new Line{Item="Ring",Rate=100,Qty=1,Extra={{"Net","2.5"},{"Making","25"}}});
  if(Draft().Total()!=275||history.Rows.Count!=0)throw new Exception("Company separation");
  Clear();LoadShop(shops.First());
  tabs.SelectedIndex=4;Application.DoEvents();
  
  
 }
}

static class Styles {
 public static string[] Names={"Ocean","Sapphire","Slate","Plum","Copper"};
 public static Color Accent(string n){return new[]{Color.Teal,Color.RoyalBlue,Color.DarkSlateGray,Color.Indigo,Color.SaddleBrown}[Math.Max(0,Array.IndexOf(Names,n))];}
 static string Say(long n){
  string[] basic="Zero One Two Three Four Five Six Seven Eight Nine Ten Eleven Twelve Thirteen Fourteen Fifteen Sixteen Seventeen Eighteen Nineteen".Split(new[]{' '});
  if(n<20)return basic[n];
  if(n<100)return "x x Twenty Thirty Forty Fifty Sixty Seventy Eighty Ninety".Split(new[]{' '})[n/10]+(n%10==0?"":" "+Say(n%10));
  long k=n>=10000000?10000000:n>=100000?100000:n>=1000?1000:100;
  return Say(n/k)+(k==100?" Hundred":k==1000?" Thousand":k==100000?" Lakh":" Crore")+(n%k==0?"":" "+Say(n%k));
 }
 public static string Words(decimal amount){int paise=(int)(amount%1*100);return "Rupees "+Say((long)amount)+(paise==0?"":" and "+Say(paise)+" Paise")+" Only";}
}
public class Entry {
 public string Date,Details,Mode,Type,Id;
 public decimal Amount;
}
partial class MainWindow {
 CheckBox round;
 DateTimePicker due;
 TextBox upi,hidden,low,bank,lookup;
 ComboBox theme,layout;
 string signature;
 Bill editing;
 DataGridView recent,people,book,products;
 Label[] cards=new Label[4];
 Label caption,net;
 Panel chart;
 Timer auto=new Timer{Interval=20000};
 List<Entry> entries;
 static bool Blank(DataGridViewRow row){
  return row.Cells.Cast<DataGridViewCell>().All(c=>{
   var k=c.OwningColumn.Name;string v=Convert.ToString(c.Value).Trim();
   return k=="Amount"||v==""||k=="Qty"&&v=="1"||(k=="Discount"||k=="GST")&&v=="0";
  });
 }
 Exception Bad(DataGridViewRow r,string k,string why){
  var c=r.Cells[k];c.Style.BackColor=Color.MistyRose;c.ErrorText=why;
  return new Exception("Row "+(r.Index+1)+" / "+k+"  -  "+why);
 }
 decimal Number(DataGridViewRow r,string k,bool optional=false){
  string v=Cell(r,k);if(v==""&&optional)return 0;
  try{return Line.Num(v);}catch{throw Bad(r,k,v==""?"Enter a value":"Use a positive number with up to 4 decimals");}
 }
 void LoadOptions(Shop a){
  upi.Text=a.Upi;theme.SelectedItem=a.Theme;layout.SelectedItem=a.Layout;hidden.Text=a.Hidden;low.Text=a.Low.ToString();signature=a.Signature;bank.Text=a.Bank;
 }
 void SaveOptions(Shop a){
  if(upi.Text.Trim()!=""&&!Regex.IsMatch(upi.Text.Trim(),@"^[a-zA-Z0-9._-]+@[a-zA-Z0-9.-]+$"))throw new Exception("Check the UPI ID.");
  a.Upi=upi.Text.Trim();a.Theme=theme.Text;a.Layout=layout.Text;a.Hidden=hidden.Text;a.Low=Line.Num(low.Text);a.Signature=signature;a.Bank=bank.Text;
 }
 static DataGridView View(Control p,string cols){
  var t=Table(p,true);
  foreach(string c in cols.Split(new[]{'|'})){int j=t.Columns.Add(c,c);t.Columns[j].SortMode=DataGridViewColumnSortMode.NotSortable;t.Columns[j].MinimumWidth=93;}
  return t;
 }
 void SetupPro(TabPage edit,TabPage records,FlowLayoutPanel form,FlowLayoutPanel totals,FlowLayoutPanel bottom){
  foreach(DataGridView t in new[]{history,stock})foreach(DataGridViewColumn c in t.Columns)c.SortMode=DataGridViewColumnSortMode.NotSortable;
  tabs.Padding=new Point(13,10);
  var dash=Page("Dashboard");var customers=Page("Parties");var ledger=Page("Cashbook");var catalog=Page("Items");
  dash.BackColor=Color.FromArgb(241,246,249);dash.Padding=new Padding(18);
  recent=View(dash,"Bill|Date|Party|Type|Total|Balance");
  caption=LabelAt(dash,"",900);caption.Dock=DockStyle.Top;caption.Font=new Font("Segoe UI",11,FontStyle.Bold);caption.Height=48;
  chart=new Panel{Dock=DockStyle.Top,Height=155,BackColor=Color.White};dash.Controls.Add(chart);chart.Paint+=DrawChart;
  var row=new TableLayoutPanel{Dock=DockStyle.Top,ColumnCount=4,RowCount=1,Height=112,Padding=new Padding(0,8,0,10)};dash.Controls.Add(row);
  for(int i=0;i<4;i++){
   row.ColumnStyles.Add(new ColumnStyle(SizeType.Percent,25));
   var l=new Label{Dock=DockStyle.Fill,Padding=new Padding(14,0,4,0),TextAlign=ContentAlignment.MiddleLeft,Font=new Font("Segoe UI",13,FontStyle.Bold),ForeColor=Color.White,BackColor=new[]{navy,mint,Color.FromArgb(51,80,161),Color.FromArgb(152,76,32)}[i]};
   row.Controls.Add(l,i,0);cards[i]=l;
  }
  var db=Bar(dash,58);LabelAt(db,"Business overview    /    "+DateTime.Today.ToString("ddd, dd MMM yyyy"),407).Font=new Font("Segoe UI",12,FontStyle.Bold);
  Btn(db,"New bill   F2",()=>tabs.SelectedIndex=0,152,true);Btn(db,"Find customer",()=>tabs.SelectedIndex=5,151);Btn(db,"Add expense",()=>Money("Expense"),145);
  recent.CellDoubleClick+=(s,e)=>{if(e.RowIndex>=0)Guard(()=>Preview((Bill)recent.Rows[e.RowIndex].Tag));};
  round=new CheckBox{Text="Round off",ForeColor=Color.White,Width=110,Height=36};totals.Controls.Add(round);round.CheckedChanged+=(s,e)=>Recalc();
  LabelAt(totals,"Due on",66).ForeColor=Color.White;due=new DateTimePicker{ShowCheckBox=true,Checked=false,Width=164,Format=DateTimePickerFormat.Short,Margin=new Padding(2,9,2,0)};totals.Controls.Add(due);
  Btn(bottom,"Find item  F3",()=>tabs.SelectedIndex=7,134);Btn(bottom,"Recover",Recover,100);
  var prefs=Bar(form,81);prefs.Dock=DockStyle.None;prefs.Width=932;
  theme=Pick(prefs,"Invoice colour",155,Styles.Names);layout=Pick(prefs,"Layout",145,"Classic","Compact","Minimal");upi=Txt(prefs,"UPI ID for unpaid sales",248);low=Txt(prefs,"Low stock level",133);
  Btn(prefs,"Signature",()=>{string previous=logo;try{logo=signature;PickLogo();signature=logo;}finally{logo=previous;}},126);
  bank=Txt(form,"Bank details on invoice",875);hidden=Txt(form,"Hide these extra columns on print only (comma separated)",875);
  var change=Bar(form,57);change.Dock=DockStyle.None;change.Width=900;
  Btn(change,"Clear signature",()=>signature="",155);Btn(change,"Save business",Apply,165,true);
  grid.RowPostPaint+=(s,e)=>{TextRenderer.DrawText(e.Graphics,(e.RowIndex+1).ToString(),grid.Font,new Rectangle(e.RowBounds.Left,e.RowBounds.Top,34,e.RowBounds.Height),Color.Gray,TextFormatFlags.HorizontalCenter|TextFormatFlags.VerticalCenter);};
  grid.EditingControlShowing+=(s,e)=>{
   var tb=e.Control as TextBox;if(tb==null)return;
   tb.AutoCompleteMode=AutoCompleteMode.None;tb.AutoCompleteSource=AutoCompleteSource.None;
   if(grid.CurrentCell.ColumnIndex==0){
    var names=new AutoCompleteStringCollection();names.AddRange(bills.Where(x=>!x.Cancelled).SelectMany(x=>x.Lines).Select(x=>x.Item).Distinct().ToArray());
    tb.AutoCompleteCustomSource=names;tb.AutoCompleteSource=AutoCompleteSource.CustomSource;tb.AutoCompleteMode=AutoCompleteMode.SuggestAppend;
   }
  };
  grid.CellEndEdit+=(s,e)=>{if(!busy&&e.ColumnIndex==0&&e.RowIndex>=0)Guard(()=>Suggest(grid.Rows[e.RowIndex]));};
  phone.Leave+=(s,e)=>{if(phone.Text.Trim().Length<6)return;var b=bills.LastOrDefault(x=>x.Phone==phone.Text.Trim()&&!x.Cancelled);if(b!=null&&party.Text=="")Contact(b);};
  var extra=Bar(records,53,DockStyle.Bottom);
  Btn(extra,"Edit bill",()=>{var b=Selected();if(b.Cancelled)throw new Exception("Cancelled bill");if(Discard())Populate(b,true);},110,true);
  Btn(extra,"Revisions",Versions);Btn(extra,"Payments",()=>{var b=Selected();Tell("Cumulative paid INR "+b.Paid.ToString("N2")+"\nFollow-up receipts\n"+string.Join("\n",b.Receipts));});
  Btn(extra,"WhatsApp reminder",()=>Share(Selected()),189);Btn(extra,"Copy summary",()=>Clipboard.SetText(MessageFor(Selected())),151);
  people=View(customers,"Party|Mobile|Sales|Sale dues|Purchases|Payable|Last bill");
  var pc=Bar(customers,78);lookup=Txt(pc,"Name or mobile",271);lookup.TextChanged+=(s,e)=>Contacts();
  Btn(pc,"Use on bill",()=>{Contact(Person());tabs.SelectedIndex=0;},138,true);
  Btn(pc,"View history",()=>{var b=Person();from.Checked=to.Checked=false;search.Text=b.Phone==""?b.Party:b.Phone;tabs.SelectedIndex=1;},148);
  Btn(pc,"Export CSV",()=>Csv(people));
  book=View(ledger,"Date|Category|Details|Method|In|Out");
  var cash=Bar(ledger,58);Btn(cash,"+ Expense",()=>Money("Expense"),135,true);Btn(cash,"+ Income",()=>Money("Income"));Btn(cash,"Export CSV",()=>Csv(book));
  net=LabelAt(Bar(ledger,56,DockStyle.Bottom),"",1050);
  products=View(catalog,"Item|Barcode|Last rate|GST %|Source|Last party|Date");
  var itemBar=Bar(catalog,80);var filter=Txt(itemBar,"Search or scan a barcode",273);filter.TextChanged+=(s,e)=>ProductList(filter.Text);
  Btn(itemBar,"Add to bill",UseProduct,140,true);Btn(itemBar,"Save item",NewItem);Btn(itemBar,"Export CSV",()=>Csv(products));
  products.CellDoubleClick+=(s,e)=>{if(e.RowIndex>=0)Guard(UseProduct);};
  filter.KeyDown+=(s,e)=>{if(e.KeyCode==Keys.Enter){e.SuppressKeyPress=true;Guard(UseProduct);}};
  auto.Tick+=(s,e)=>{if(shop==null||busy||editing!=null||shop.Name==""||grid.IsCurrentCellInEditMode)return;try{SaveDraft();}catch(Exception ex){summary.Text="Draft error: "+ex.Message;}};
  auto.Start();FormClosed+=(s,e)=>auto.Dispose();
  KeyDown+=(s,e)=>{
   if(e.KeyCode==Keys.F2)tabs.SelectedIndex=0;
   else if(e.KeyCode==Keys.F3){tabs.SelectedIndex=7;filter.Focus();}
   else if(e.KeyCode==Keys.F4){tabs.SelectedIndex=5;lookup.Focus();}
   else if(e.KeyCode==Keys.F5)RefreshBooks();
   else if(e.Control&&e.KeyCode==Keys.B)Guard(Backup);
   else if(tabs.SelectedIndex==0&&e.KeyCode==Keys.F6)Guard(Hold);
   else if(tabs.SelectedIndex==0&&(e.KeyCode==Keys.F7||e.Control&&e.KeyCode==Keys.P))Guard(()=>Preview(Draft()));
   else if(tabs.SelectedIndex==0&&e.Control&&e.KeyCode==Keys.S)Guard(Save);
   else if(e.KeyCode==Keys.F11)WindowState=WindowState==FormWindowState.Maximized?FormWindowState.Normal:FormWindowState.Maximized;
   else if(e.KeyCode==Keys.F1)Tell("F2 Bill    F3 Items    F4 Parties    F5 Refresh\nF6 Hold    F7 Preview    F8 Save    Ctrl+B Backup\nCtrl+P Print preview    F11 Maximise / Restore");
   else return;
   e.SuppressKeyPress=true;
  };
 }
 void SaveDraft(){
  Bill b;try{b=Draft(false);}catch{return;}
  Store.Put("D"+shop.Id,b);
 }
 void DeleteDraft(){Store.Run("DELETE FROM docs WHERE id='D"+shop.Id.Replace("'","''")+"'");}
 void Recover(){
  var b=Store.Read<Bill>("D"+shop.Id).FirstOrDefault();if(b==null)throw new Exception("No complete auto-saved draft. Auto-save runs every 20 seconds after leaving a cell.");
  if(Discard())Populate(b,false);
 }
 void Populate(Bill b,bool edit){
  if(b.Seller.Fields!=shop.Fields||b.Seller.Formula!=shop.Formula)throw new Exception("This document needs its original fields and formula.");
  Clear();editing=edit?b:null;Contact(b);kind.SelectedItem=b.Kind;date.Value=Day(b);
  note.Text=b.Note;pay.SelectedItem=b.Payment;paid.Text=b.Paid.ToString();mode.SelectedItem=b.Mode;gst.Checked=b.Gst;inc.Checked=b.Inclusive;round.Checked=b.Round;
  if(!string.IsNullOrEmpty(b.DueDate)){due.Value=DateTime.ParseExact(b.DueDate,"dd MMM yyyy",CultureInfo.InvariantCulture);due.Checked=true;}
  foreach(var l in b.Lines)Fill(l);
  tabs.SelectedIndex=0;Recalc();
 }
 void SelectDraft(){
  string prefix="H"+shop.Id;
  var held=Store.Read<Bill>(prefix);var ids=Store.Run("SELECT id FROM docs WHERE id LIKE '"+prefix.Replace("'","''")+"%' ORDER BY rowid");
  if(held.Count==0)throw new Exception("No bills on hold.");
  using(var f=new Form{Text="Resume bill",Size=new Size(630,420),StartPosition=FormStartPosition.CenterParent,Font=Font}){
   var t=View(f,"Date|Party|Items|Total");
   foreach(var b in held)t.Rows.Add(b.Date,b.Party,b.Lines.Count,b.Total());
   Btn(Bar(f,56,DockStyle.Bottom),"Resume",()=>{if(!Discard())return;int i=t.CurrentRow.Index;Populate(held[i],false);SaveDraft();Store.Run("DELETE FROM docs WHERE id='"+ids[i].Replace("'","''")+"'");f.Close();});f.ShowDialog(this);
  }
 }
 void Snapshot(string tag){
  if(!File.Exists(Store.FileName))return;
  string path=Path.Combine(Path.GetDirectoryName(Store.FileName),"Backups");Directory.CreateDirectory(path);
  string dest=Path.Combine(path,DateTime.Today.ToString("yyyyMMdd")+"-"+tag+".sqlite");
  if(tag=="daily"&&File.Exists(dest))return;
  File.Copy(Store.FileName,dest+".new",true);
  if(File.Exists(dest))File.Replace(dest+".new",dest,null);else File.Move(dest+".new",dest);
 }
 void Versions(){
  var b=Selected();var list=Store.Read<Bill>("V"+shop.Id).Where(x=>x.No==b.No).ToList();
  if(list.Count==0)throw new Exception("No prior versions.");
  using(var f=new Form{Text="Old versions / "+b.No,Size=new Size(700,400),Font=Font,StartPosition=FormStartPosition.CenterParent}){
   var t=View(f,"Revision|Party|Total|Paid");int i=0;foreach(var v in list)t.Rows.Add(++i,v.Party,v.Total(),v.Paid);
   Btn(Bar(f,56,DockStyle.Bottom),"Preview",()=>Preview(list[t.CurrentRow.Index]));f.ShowDialog(this);
  }
 }
 static string MessageFor(Bill b){
  if(b.Cancelled||b.Kind!="Sale"||b.Total()<=b.Paid)throw new Exception("Select an unpaid sale.");
  return "Hello "+b.Party+", INR "+(b.Total()-b.Paid).ToString("N2")+" is pending on invoice "+b.No+" dated "+b.Date+". Thank you, "+b.Seller.Name;
 }
 void Share(Bill b){
  string m=MessageFor(b),n=Regex.Replace(b.Phone,"[^0-9]","");if(n.Length==10)n="91"+n;
  if(n.Length<11||n.Length>15)throw new Exception("Check mobile number.");
  if(Yes("Open WhatsApp draft for +"+n+"?\n"+m))System.Diagnostics.Process.Start("https://wa.me/"+n+"?text="+Uri.EscapeDataString(m));
 }
 void Contact(Bill b){party.Text=b.Party;phone.Text=b.Phone;buyerAddr.Text=b.Address;buyerGST.Text=b.Gstin;}
 Bill Person(){if(people.CurrentRow==null)throw new Exception("Select a party.");return (Bill)people.CurrentRow.Tag;}
 void Contacts(){
  people.Rows.Clear();
  foreach(var a in bills.Where(x=>!x.Cancelled&&(x.Party+" "+x.Phone).IndexOf(lookup.Text,StringComparison.OrdinalIgnoreCase)>=0).GroupBy(x=>new{x.Party,x.Phone})){
   var sales=a.Where(x=>x.Kind=="Sale");var buys=a.Where(x=>x.Kind=="Purchase");
   people.Rows[people.Rows.Add(a.Key.Party,a.Key.Phone,sales.Sum(x=>x.Total()),sales.Sum(x=>x.Total()-x.Paid),buys.Sum(x=>x.Total()),buys.Sum(x=>x.Total()-x.Paid),a.Last().Date)].Tag=a.Last();
  }
 }
 static DateTime Day(Bill b){return DateTime.ParseExact(b.Date,"dd MMM yyyy",CultureInfo.InvariantCulture);}
 void RefreshPro(){
  if(shop==null)return;
  entries=Store.Read<Entry>("E"+shop.Id);recent.Rows.Clear();book.Rows.Clear();
  var active=bills.Where(b=>!b.Cancelled&&b.Kind!="Quotation").ToList();
  var sales=active.Where(b=>b.Kind=="Sale");
  DateTime today=DateTime.Today;
  cards[0].Text="Sales today\nINR "+sales.Where(x=>Day(x)==today).Sum(b=>b.Total()).ToString("N2");
  cards[1].Text="Sales this month\nINR "+sales.Where(x=>Day(x).ToString("yyyyMM")==today.ToString("yyyyMM")).Sum(b=>b.Total()).ToString("N2");
  cards[2].Text="Sales outstanding\nINR "+sales.Sum(b=>b.Total()-b.Paid).ToString("N2");
  cards[3].Text="Expenses this month\nINR "+entries.Where(x=>x.Type=="Expense"&&x.Date.EndsWith(today.ToString("MMM yyyy"))).Sum(x=>x.Amount).ToString("N2");
  foreach(var b in active.AsEnumerable().Reverse().Take(20))recent.Rows[recent.Rows.Add(b.No,b.Date,b.Party,b.Kind,b.Total(),b.Total()-b.Paid)].Tag=b;
  caption.Text="Recent documents     /     "+sales.Count(b=>b.Paid<b.Total()&&!string.IsNullOrEmpty(b.DueDate)&&DateTime.ParseExact(b.DueDate,"dd MMM yyyy",CultureInfo.InvariantCulture)<today)+" overdue sales";
  decimal income=0,expense=0;
  foreach(var b in active){
   bool plus=b.Kind=="Sale"||b.Kind=="Purchase return";
   if(plus)income+=b.Paid;else expense+=b.Paid;
   book.Rows.Add(b.Date,b.Kind,b.No+"  "+b.Party,b.Payment,plus?b.Paid:0,plus?0:b.Paid);
  }
  foreach(var x in entries){
   bool plus=x.Type=="Income";if(plus)income+=x.Amount;else expense+=x.Amount;
   book.Rows.Add(x.Date,x.Type,x.Details,x.Mode,plus?x.Amount:0,plus?0:x.Amount);
  }
  net.Text=string.Format("All methods    /    In  {0:N2}       Out  {1:N2}       Net  {2:N2}     •     Bill payments grouped by document date",income,expense,income-expense);
  chart.Invalidate();Contacts();ProductList("");
 }
 void DrawChart(object sender,PaintEventArgs e){
  if(bills==null)return;
  var g=e.Graphics;g.DrawString("Sales    /    Last 7 days (INR)",Font,Brushes.DarkSlateGray,16,8);
  decimal[] v=Enumerable.Range(-6,7).Select(i=>bills.Where(x=>!x.Cancelled&&x.Kind=="Sale"&&Day(x)==DateTime.Today.AddDays(i)).Sum(x=>x.Total())).ToArray();
  int w=(chart.Width-40)/7;
  for(int i=0;i<7;i++){int x=20+i*w,h=(int)(v[i]*64/Math.Max(1,v.Max()));g.FillRectangle(i==6?Brushes.Teal:Brushes.LightSeaGreen,x,118-h,w-18,h+1);g.DrawString(v[i].ToString("0.##"),Font,Brushes.DarkSlateGray,x,96-h);g.DrawString(DateTime.Today.AddDays(i-6).ToString("ddd dd"),Font,Brushes.SlateGray,x,124);}
 }
 void Money(string category){
  if(shop.Name=="")throw new Exception("Save a business first.");
  using(var f=new Form{Text=category,Size=new Size(660,211),Font=Font,StartPosition=FormStartPosition.CenterParent}){
   var bar=Bar(f,84);var desc=Txt(bar,"Description",275);var value=Txt(bar,"Amount",143);var method=Pick(bar,"Mode",143,"Cash","UPI","Bank","Card");
   Btn(Bar(f,56,DockStyle.Bottom),"Save",()=>{
    var x=new Entry{Date=DateTime.Today.ToString("dd MMM yyyy"),Details=desc.Text,Mode=method.Text,Amount=Line.R(Line.Num(value.Text)),Type=category,Id=Guid.NewGuid().ToString("N")};
    if(x.Amount==0||x.Details.Trim()=="")throw new Exception("Enter details and amount.");
    Store.Put("E"+shop.Id+x.Id,x,true);RefreshPro();f.Close();
   });f.ShowDialog(this);
  }
 }
 void ProductList(string filter){
  products.Rows.Clear();
  foreach(var l in Store.Read<Line>("P"+shop.Id))AddItem(l,filter,"Catalog","","");
  var rows=from b in bills.AsEnumerable().Reverse() where !b.Cancelled from l in b.Lines select new{b,l};
  foreach(var g in rows.GroupBy(x=>new{x.l.Item,x.b.Kind,x.b.Party,code=E(x.l,"Barcode")})){
   var x=g.First();AddItem(x.l,filter,x.b.Kind,x.b.Party,x.b.Date);
  }
 }
 void AddItem(Line l,string filter,string source,string customer,string when){
  if((l.Item+" "+E(l,"Barcode")+" "+customer).IndexOf(filter,StringComparison.OrdinalIgnoreCase)<0)return;
  products.Rows[products.Rows.Add(l.Item,E(l,"Barcode"),l.Rate,l.Tax,source,customer,when)].Tag=l;
 }
 void NewItem(){
  if(shop.Name=="")throw new Exception("Save a business first.");
  using(var f=new Form{Text="Add or update item by name",Size=new Size(710,205),Font=Font,StartPosition=FormStartPosition.CenterParent}){
   var r=Bar(f,78);var n=Txt(r,"Name",230);var c=Txt(r,"Barcode",164);var v=Txt(r,"Selling rate",121);var t=Txt(r,"GST %",110);t.Text="0";
   Btn(Bar(f,56,DockStyle.Bottom),"Save",()=>{
    var l=new Line{Item=n.Text.Trim(),Qty=1,Rate=Line.Num(v.Text),Tax=Line.Num(t.Text),Extra={{"Barcode",c.Text.Trim()}}};if(l.Item==""||l.Tax>100)throw new Exception("Check name and GST.");
    Store.Put("P"+shop.Id+Convert.ToBase64String(Encoding.UTF8.GetBytes(l.Item.ToUpperInvariant())),l);ProductList("");f.Close();
   });f.ShowDialog(this);
  }
 }
 void UseProduct(){
  if(products.CurrentRow==null)throw new Exception("Select item.");
  var l=(Line)products.CurrentRow.Tag;Fill(new Line{Item=l.Item,Qty=1,Rate=l.Rate,Tax=l.Tax,Extra=new Dictionary<string,string>{{"Barcode",E(l,"Barcode")}}});tabs.SelectedIndex=0;Recalc();
 }
 void Suggest(DataGridViewRow r){
  if(r.IsNewRow||Cell(r,"Rate")!=""||Cell(r,"Item")=="")return;
  var q=Cell(r,"Item");
  Func<Line,bool> match=l=>l.Item.Equals(q,StringComparison.OrdinalIgnoreCase)||E(l,"Barcode")==q;
  var sales=bills.Where(x=>!x.Cancelled&&x.Kind==kind.Text).Reverse();
  var l0=sales.Where(b=>party.Text!=""&&party.Text==b.Party&&phone.Text==b.Phone).SelectMany(x=>x.Lines).FirstOrDefault(match)??Store.Read<Line>("P"+shop.Id).FirstOrDefault(match)??sales.SelectMany(x=>x.Lines).FirstOrDefault(match);
  if(l0==null)return;r.Cells["Item"].Value=l0.Item;r.Cells["Rate"].Value=l0.Rate;r.Cells["GST"].Value=l0.Tax;if(keys.Contains("Barcode"))r.Cells["Barcode"].Value=E(l0,"Barcode");Recalc();
 }
 void CheckPro(){
  var a=grid.Rows[1];a.Cells["Qty"].Value=1;a.Cells["Discount"].Value=0;
  if(Draft().Total()!=283.50m)throw new Exception("Blank row failed");
  a.Cells["Item"].Value="Missing rate";
  try{Draft();throw new Exception("Accepted missing rate");}catch(Exception e){if(!e.Message.Contains("Row 2 / Rate"))throw;}
  grid.Rows.Remove(a);round.Checked=true;if(Draft().Total()!=284)throw new Exception("Rounding");
  SaveDraft();if(Store.Read<Bill>("D"+shop.Id).Count!=1)throw new Exception("Draft");
  Snapshot("test");DeleteDraft();
  var b=Draft();b.Paid=0;b.Seller.Upi="demo@example";b.Seller.Bank="Sample only";b.Seller.Gstin="SAMPLE";b.Seller.Theme="Sapphire";
  using(var img=new Paper().Render(b))Paper.Export(img,"Test-QR.pdf");
  foreach(int mm in new[]{58,80,148})using(var testimg=mm<148?Paper.Receipt(b,mm):new Paper().Render(b))Paper.Export(testimg,"sample"+mm+".pdf",mm);
  b.Seller.Upi="";b.Seller.Bank="";b.Seller.Gstin="";
  Clear();foreach(var price in new[]{15000,10000,10000})Fill(new Line{Item="Service",Qty=1,Rate=price,Discount=grid.Rows.Count==3?0:2});
  grid.Rows.Add();if(Draft().Total()!=34500)throw new Exception("Service regression");
  Console.WriteLine("Blank row, partial input, 34500 total, round-off, auto-save, backup and QR rendering OK");
 }
}
