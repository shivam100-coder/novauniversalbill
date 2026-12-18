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

[assembly: System.Reflection.AssemblyFileVersion("1.0.1.0")]
public class Shop {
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
 public decimal Paid;
 public List<Line> Lines=new List<Line>();
 public decimal Total(){return Lines.Sum(x=>x.Due);}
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
    int rh=Math.Min(84,810/b.Lines.Count), pos=466;
    if(rh<24)throw new Exception("Maximum 33 lines on one A4 invoice. Split this bill.");
    int i=0;
    foreach(var l in b.Lines){
     if(i++%2==0)Box(64,pos,1112,rh,Color.FromArgb(244,247,250));
     string details=string.Join("   ",l.Extra.Where(k=>k.Value!="").Select(k=>k.Key+": "+k.Value));
     row(new[]{l.Item+(details==""?"":(rh>=48?"\n":"  ")+details),l.Qty.ToString("0.####"),l.Rate.ToString("0.00##"),l.Discount.ToString(),l.Tax.ToString(),l.Due.ToString("N2")},pos,rh,false);
     pos+=rh;
    }
    Box(64,pos,1112,2,teal);
    int y0=Math.Min(1292,pos+30);
    T("NOTES & TERMS",64,y0,555,36,17,true);
    T((b.Inclusive&&b.Gst?"Rates include GST. ":"")+b.Note+"\n"+a.Terms,64,y0+40,550,144,19);
    Action<string,decimal> sum=(label,v)=>{T(label,645,y0,260,40,20);T(v.ToString("N2"),905,y0,258,40,21,true,true);y0+=42;};
    sum(b.Gst?"Taxable value":"Subtotal",b.Total()-b.Tax());
    if(b.Gst){
     if(b.Mode=="IGST")sum("IGST",b.Tax());
     else{decimal half=Line.R(b.Tax()/2);sum("CGST",half);sum("SGST",b.Tax()-half);}
    }
    Box(636,y0,540,60,teal);T("TOTAL   INR",647,y0,230,60,23,true,false,true);T(b.Total().ToString("N2"),877,y0,284,60,26,true,true,true);y0+=65;
    if(b.Kind!="Quotation"){sum("Paid / "+b.Payment,b.Paid);sum("Balance",b.Total()-b.Paid);}
    Box(64,1624,1112,2,ink);T("Authorised signatory",738,1635,438,47,18,true,true);
    T(a.Name,64,1635,670,47,18);
   }
   return bmp;
  }catch{bmp.Dispose();throw;}
 }
 public static void Export(Bitmap img,string path){
  using(var doc=new PdfDocument()){
   var page=doc.AddPage();page.Size=PdfSharp.PageSize.A4;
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
class MainWindow:Form {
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
  Text="NovaBill Universal 1.0.1   |   Novacraft Technology";Font=new Font("Segoe UI",10);ForeColor=navy;BackColor=Color.White;
  MinimumSize=new Size(1000,660);Size=new Size(1280,800);WindowState=FormWindowState.Maximized;
  Controls.Add(tabs);
  var top=Bar(this,77);top.BackColor=navy;
  var title=LabelAt(top,"   NovaBill  /  Universal",340);title.Font=new Font("Segoe UI",18,FontStyle.Bold);title.ForeColor=Color.White;title.Height=56;
  company=Pick(top,"Business",300);company.Parent.Controls[0].ForeColor=Color.White;
  company.SelectedIndexChanged+=(s,e)=>{if(!busy&&company.SelectedIndex>=0){if(!Discard()){busy=true;company.SelectedIndex=shops.IndexOf(shop);busy=false;return;}LoadShop(shops[company.SelectedIndex]);}};
  Btn(top,"+ Business",()=>{if(Discard())LoadShop(new Shop());},135,true);
  Btn(top,"Backup",Backup,110);Btn(top,"Restore",Restore,110);
  var edit=Page("New bill");var records=Page("History  &  dues");var inventory=Page("Stock");var settings=Page("Business  &  columns");
  grid=Table(edit,false);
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
  Btn(bottom,"Hold",Hold,76);Btn(bottom,"Resume",Resume,94);Btn(bottom,"Clear",()=>{if(Discard())Clear();},83);
  Btn(bottom,"Preview",()=>Preview(Draft()),113);
  Btn(bottom,"Save bill  F8",Save,139,true);
  summary=LabelAt(bottom,"",440);summary.Font=new Font("Segoe UI",11,FontStyle.Bold);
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
  Btn(tools,"Cancel entry",()=>{var b=Selected();if(!b.Cancelled&&Yes("Cancel "+b.No+" and reverse stock?")){b.Cancelled=true;UpdateBill(b);}},132);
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
  KeyPreview=true;KeyDown+=(s,e)=>{if(e.KeyCode==Keys.F8&&tabs.SelectedIndex==0){e.Handled=true;Guard(Save);}};
  FormClosing+=(s,e)=>{if(!Discard())e.Cancel=true;};
  Reload(null);
 }
 bool Discard(){return grid.Rows.Cast<DataGridViewRow>().All(x=>x.IsNewRow)&&party.Text==""||Yes("Discard the current unsaved bill?");}
 void Reload(string id){
  shops=Store.Read<Shop>("S");busy=true;company.Items.Clear();foreach(var s in shops)company.Items.Add(s.Name);busy=false;
  LoadShop(shops.Find(x=>x.Id==id)??shops.FirstOrDefault()??new Shop());
 }
 void LoadShop(Shop s){
  busy=true;shop=s;company.SelectedIndex=shops.IndexOf(s);name.Text=s.Name;address.Text=s.Address;taxid.Text=s.Gstin;prefix.Text=s.Prefix;type.SelectedItem=s.Type;fields.Text=s.Fields;formula.Text=s.Formula;terms.Text=s.Terms;logo=s.Logo;
  keys=KeysFor(s.Fields);grid.Columns.Clear();
  foreach(string k in new[]{"Item"}.Concat(keys).Concat(new[]{"Qty","Rate","Discount","GST","Amount"})){
   var c=grid.Columns[grid.Columns.Add(k,k=="Discount"?"Disc %":k=="GST"?"GST %":k)];
   c.MinimumWidth=k=="Item"?175:k=="Amount"?112:87;c.FillWeight=k=="Item"?210:100;c.SortMode=DataGridViewColumnSortMode.NotSortable;c.ReadOnly=k=="Amount";
  }
  bills=Store.Read<Bill>("B"+s.Id);busy=false;Clear();RefreshBooks();tabs.SelectedIndex=s.Name==""?3:0;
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
  Store.Put("S"+next.Id,next);Reload(next.Id);
 }
 void Clear(){
  busy=true;grid.Rows.Clear();party.Text=phone.Text=buyerAddr.Text=buyerGST.Text=paid.Text=note.Text="";kind.SelectedIndex=0;date.Value=DateTime.Today;pay.SelectedIndex=0;gst.Checked=inc.Checked=false;busy=false;Toggle();
 }
 void Toggle(){if(busy)return;grid.Columns["GST"].Visible=inc.Enabled=mode.Enabled=buyerGST.Enabled=gst.Checked;Recalc();}
 static string Cell(DataGridViewRow r,string key){return Convert.ToString(r.Cells[key].Value).Trim();}
 Bill Draft(bool commit=true){
  if(commit)grid.EndEdit();
  if(shop.Name=="")throw new Exception("Save your business first.");
  var b=new Bill{Seller=shop,Party=party.Text.Trim()==""?"Walk-in":party.Text.Trim(),Phone=phone.Text,Address=buyerAddr.Text,Gstin=buyerGST.Text,Kind=kind.Text,Payment=pay.Text,Date=date.Value.ToString("dd MMM yyyy"),No=shop.Prefix+"-"+(bills.Count+1).ToString("00000"),Note=note.Text,Gst=gst.Checked,Inclusive=gst.Checked&&inc.Checked,Mode=mode.Text};
  foreach(DataGridViewRow r in grid.Rows){
   if(r.IsNewRow)continue;
   var l=new Line{Item=Cell(r,"Item"),Qty=Line.Num(Cell(r,"Qty")),Rate=Line.Num(Cell(r,"Rate")),Discount=Line.Num(Cell(r,"Discount")==""?"0":Cell(r,"Discount")),Tax=b.Gst?Line.Num(Cell(r,"GST")==""?"0":Cell(r,"GST")):0};
   foreach(var k in keys)l.Extra[k]=Cell(r,k);
   l.Calculate(shop.Formula,b.Gst,b.Inclusive);r.Cells["Amount"].Value=l.Due.ToString("N2");b.Lines.Add(l);
  }
  if(b.Lines.Count==0)throw new Exception("Enter an item to begin.");
  b.Paid=b.Kind=="Quotation"?0:paid.Text==""?(pay.Text=="Credit"?0:b.Total()):Line.R(Line.Num(paid.Text));
  if(b.Paid>b.Total())throw new Exception("Paid amount exceeds total.");
  return b;
 }
 void Recalc(){
  if(busy)return;
  try{Bill b=Draft(false);summary.Text="INR "+b.Total().ToString("N2")+(b.Gst?"    GST "+b.Tax().ToString("N2"):"")+(b.Kind=="Quotation"?"":"    Due "+(b.Total()-b.Paid).ToString("N2"));}
  catch(Exception e){summary.Text=e.Message;}
 }
 void Save(){
  var b=Draft();
  if(b.Gst&&string.IsNullOrWhiteSpace(shop.Gstin))throw new Exception("Enter your GSTIN in Business & columns first.");
  using(var img=new Paper().Render(b)){}
  Store.Put("B"+shop.Id+b.No,b,true);bills.Add(b);Clear();RefreshBooks();Preview(b);
 }
 void Hold(){
  var b=Draft();
  if(Store.Read<Bill>("H"+shop.Id).Count>0&&!Yes("Replace the existing held bill for this business?"))return;
  Store.Put("H"+shop.Id,b);Clear();Tell("Saved to the held bill slot. Resume restores this draft.");
 }
 void Resume(){
  var b=Store.Read<Bill>("H"+shop.Id).FirstOrDefault();if(b==null)throw new Exception("No held bill.");
  if(b.Seller.Fields!=shop.Fields||b.Seller.Formula!=shop.Formula)throw new Exception("Restore prior columns and formula before resuming this bill.");
  if(!Discard())return;
  Clear();party.Text=b.Party;phone.Text=b.Phone;buyerAddr.Text=b.Address;buyerGST.Text=b.Gstin;
  kind.SelectedItem=b.Kind;date.Value=DateTime.ParseExact(b.Date,"dd MMM yyyy",CultureInfo.InvariantCulture);
  note.Text=b.Note;pay.SelectedItem=b.Payment;paid.Text=b.Paid.ToString();mode.SelectedItem=b.Mode;gst.Checked=b.Gst;inc.Checked=b.Inclusive;
  foreach(var l in b.Lines)Fill(l);
  Recalc();Store.Run("DELETE FROM docs WHERE id='H"+shop.Id.Replace("'","''")+"'");
 }
 void Preview(Bill b){
  using(var img=new Paper().Render(b))using(var f=new Form{Text=b.No+"   /   "+b.Party,Size=new Size(850,850),StartPosition=FormStartPosition.CenterParent,Font=Font,MinimizeBox=false}){
   var p=new Panel{Dock=DockStyle.Fill,AutoScroll=true,BackColor=Color.SlateGray};f.Controls.Add(p);
   var pic=new PictureBox{Image=img,Dock=DockStyle.Fill,SizeMode=PictureBoxSizeMode.Zoom};p.Controls.Add(pic);
   var bar=Bar(f,60);
   Btn(bar,"Save PDF",()=>{
    using(var dlg=new SaveFileDialog{FileName=b.No+".pdf",Filter="PDF|*.pdf"})if(dlg.ShowDialog()==DialogResult.OK)Paper.Export(img,dlg.FileName);
   },135,true);
   Btn(bar,"Print A4",()=>{
    using(var doc=new PrintDocument{DocumentName=b.No})using(var dlg=new PrintDialog{Document=doc,UseEXDialog=true}){
     if(dlg.ShowDialog()!=DialogResult.OK)return;
     var a4=doc.PrinterSettings.PaperSizes.Cast<PaperSize>().FirstOrDefault(x=>x.Kind==PaperKind.A4);
     if(a4!=null)doc.DefaultPageSettings.PaperSize=a4;
     doc.DefaultPageSettings.Landscape=false;
     doc.PrintPage+=(s,e)=>{
      var area=e.PageSettings.PrintableArea;
      float scale=Math.Min(area.Width/img.Width,area.Height/img.Height);
      float w=img.Width*scale,h=img.Height*scale;
      e.Graphics.DrawImage(img,(area.Width-w)/2,(area.Height-h)/2,w,h);e.HasMorePages=false;
     };
     doc.Print();
    }
   },120);
   Btn(bar,"Zoom / Fit",()=>{if(pic.Dock==DockStyle.Fill){pic.Dock=DockStyle.None;pic.Size=new Size(992,1403);}else{p.AutoScrollPosition=Point.Empty;pic.Dock=DockStyle.Fill;}});
   Btn(bar,"Close",()=>f.Close(),100);
   f.ShowDialog(this);pic.Image=null;
  }
 }
 Bill Selected(){if(history.CurrentRow==null)throw new Exception("Select an entry.");return shown[history.CurrentRow.Index];}
 void UpdateBill(Bill b){try{Store.Put("B"+shop.Id+b.No,b);}finally{bills=Store.Read<Bill>("B"+shop.Id);RefreshBooks();}}
 void Receive(){
  var b=Selected();if(b.Cancelled||b.Kind=="Quotation"||b.Total()<=b.Paid)throw new Exception("No outstanding balance.");
  using(var f=new Form{Text="Payment   /   "+b.No,Size=new Size(410,210),StartPosition=FormStartPosition.CenterParent,Font=Font}){
   var bar=Bar(f,85);var val=Txt(bar,"Amount",170);var m=Pick(bar,"Method",165,"Cash","UPI","Bank","Card");
   Btn(Bar(f,60,DockStyle.Bottom),"Record",()=>{
    decimal amount=Line.R(Line.Num(val.Text));if(amount<=0||b.Paid+amount>b.Total())throw new Exception("Enter an amount within balance.");
    b.Payment=b.Paid==0?m.Text:"Mixed";b.Paid+=amount;UpdateBill(b);f.Close();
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
  history.Rows.Clear();
  foreach(var b in shown)history.Rows.Add(b.No,b.Date,b.Kind,b.Party,b.Phone,b.Total().ToString("N2"),b.Paid.ToString("N2"),b.Cancelled||b.Kind=="Quotation"?"-":(b.Total()-b.Paid).ToString("N2"),b.Cancelled?"Cancelled":b.Kind=="Quotation"?"Quote":b.Total()==b.Paid?"Paid":"Open");
  var sales=shown.Where(b=>!b.Cancelled&&b.Kind=="Sale");
  stats.Text=string.Format("{0} records      Sales  {1:N2}      Sales GST  {2:N2}      Receivable on sales  {3:N2}      Returns  {4:N2}      Purchases  {5:N2}",shown.Count,sales.Sum(b=>b.Total()),sales.Sum(b=>b.Tax()),sales.Sum(b=>b.Total()-b.Paid),shown.Where(b=>!b.Cancelled&&b.Kind=="Sale return").Sum(b=>b.Total()),shown.Where(b=>!b.Cancelled&&b.Kind=="Purchase").Sum(b=>b.Total()));
  stock.Rows.Clear();
  var items=from b in bills where !b.Cancelled&&b.Kind!="Quotation" from l in b.Lines select new{l,In=b.Kind=="Purchase"||b.Kind=="Sale return",code=string.Join(" ",new[]{E(l,"Batch"),E(l,"IMEI"),E(l,"Serial"),E(l,"Barcode"),E(l,"Size"),E(l,"Colour")}).Trim()};
  foreach(var group in items.GroupBy(x=>new{item=x.l.Item.ToUpperInvariant(),x.code})){
   var last=group.Last().l;decimal a=group.Where(x=>x.In).Sum(x=>x.l.Qty),o=group.Where(x=>!x.In).Sum(x=>x.l.Qty);
   var r=stock.Rows[stock.Rows.Add(last.Item,group.Key.code,a,o,a-o,last.Rate,E(last,"Expiry"))];r.Tag=last;if(a<=o)r.DefaultCellStyle.ForeColor=Color.Firebrick;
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
  if(!grid.Columns.Contains("Expiry")||!grid.Columns.Contains("Batch")||tabs.SelectedIndex!=0)throw new Exception("New pharmacy failed");
  Console.WriteLine("First launch and medical setup OK");
 }
 public void Check(){
  gst.Checked=true;Fill(bills[0].Lines[0]);Recalc();
  if(Draft().Total()!=283.50m||history.Rows.Count!=1||stock.Rows.Count!=3)throw new Exception("Grid test failed.");
  Clear();if(grid.Columns["GST"].Visible)throw new Exception("GST visibility");
  foreach(string k in templates.Keys){type.SelectedItem=k;KeysFor(fields.Text);}
  LoadShop(new Shop());name.Text="Test Jewels";type.SelectedItem="Jewellery";Apply();
  Fill(new Line{Item="Ring",Rate=100,Qty=1,Extra={{"Net","2.5"},{"Making","25"}}});
  if(Draft().Total()!=275||history.Rows.Count!=0)throw new Exception("Company separation");
  Clear();LoadShop(shops.First());
  tabs.SelectedIndex=0;Application.DoEvents();
  
  
 }
}
