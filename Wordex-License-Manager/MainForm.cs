using System.Data;
using System.Globalization;
using System.Text;

namespace Wordex.LicenseManager;

internal sealed class MainForm : Form
{
    private readonly LicenseDatabase db;
    private readonly LicenseCrypto crypto;
    private readonly TabControl tabs = new() { Dock=DockStyle.Fill };
    private readonly Label versionLabel = new() { Dock=DockStyle.Top, Height=44, Padding=new Padding(14,12,0,0), Font=new Font("Segoe UI",10,FontStyle.Bold) };
    private readonly TextBox request = new() { Multiline=true, Dock=DockStyle.Fill, ScrollBars=ScrollBars.Vertical };
    private readonly TextBox previous = new() { Multiline=true, Dock=DockStyle.Fill, ScrollBars=ScrollBars.Vertical };
    private readonly ComboBox modality = new() { DropDownStyle=ComboBoxStyle.DropDownList, Dock=DockStyle.Fill };
    private readonly DateTimePicker expires = new() { Format=DateTimePickerFormat.Short, Dock=DockStyle.Fill, MinDate=DateTime.Today, Value=DateTime.Today.AddDays(30) };
    private readonly CheckBox paid = new() { AutoSize=true, Text="Confirmei o recebimento do Pix" };
    private readonly Label price = new() { AutoSize=true, Font=new Font("Segoe UI",11,FontStyle.Bold) };
    private readonly TextBox output = new() { Multiline=true, ReadOnly=true, Dock=DockStyle.Fill, ScrollBars=ScrollBars.Vertical, WordWrap=true };
    private readonly Button copy = new() { Text="Copiar licença", AutoSize=true, Enabled=false };
    private readonly Button save = new() { Text="Salvar license.txt", AutoSize=true, Enabled=false };
    private readonly DataGridView licenses = Grid(), versions = Grid(), parameters = Grid();
    private decimal? shownPrice;
    private readonly Label requestLabel=new(){Text="Código da máquina", AutoSize=true};
    private readonly Label previousLabel=new(){Text="Última licença da família",AutoSize=true};
    private readonly Label expiryLabel=new(){Text="Válida até (inclusive)",AutoSize=true};
    public MainForm(LicenseDatabase db, LicenseCrypto crypto)
    {
        this.db=db;this.crypto=crypto;
        Text="WORDEX — Controle de Licenças";
        Font=new Font("Segoe UI",10);
        StartPosition=FormStartPosition.CenterScreen;
        Size=new Size(1060,770);MinimumSize=new Size(780,650);
        Controls.Add(tabs); Controls.Add(versionLabel);
        tabs.TabPages.Add(EmissionPage());tabs.TabPages.Add(ConsultPage());tabs.TabPages.Add(VersionsPage());tabs.TabPages.Add(ParametersPage());tabs.TabPages.Add(ToolsPage());
        tabs.SelectedIndexChanged+=(_,_)=>Safe(RefreshAll);
        RefreshAll();
    }
    private static DataGridView Grid()=>new()
    {
        Dock=DockStyle.Fill,ReadOnly=true,AllowUserToAddRows=false,AllowUserToDeleteRows=false,
        AllowUserToOrderColumns=true,AutoSizeColumnsMode=DataGridViewAutoSizeColumnsMode.Fill,
        SelectionMode=DataGridViewSelectionMode.FullRowSelect,MultiSelect=false,RowHeadersVisible=false,
        BackgroundColor=SystemColors.Window,BorderStyle=BorderStyle.FixedSingle
    };
    private static Button Btn(string text,Action action)
    {var b=new Button{Text=text,AutoSize=true,Padding=new Padding(4)};b.Click+=(_,_)=>action();return b;}
    private static FlowLayoutPanel Actions(params Control[] items)
    {var p=new FlowLayoutPanel{Dock=DockStyle.Fill,AutoSize=true,WrapContents=true,Padding=new Padding(0,4,0,4)};p.Controls.AddRange(items);return p;}
    private static TabPage Page(string title)=>new(title){Padding=new Padding(14)};
    private void Safe(Action a)
    {
        try{a();}
        catch(Exception ex){MessageBox.Show(this,ex.Message,"WORDEX",MessageBoxButtons.OK,MessageBoxIcon.Warning);}
    }
    private void RefreshAll()
    {
        try{versionLabel.Text="Versão vigente: "+db.CurrentVersion();}
        catch(InvalidOperationException){versionLabel.Text="Nenhuma versão cadastrada";}
        licenses.DataSource=db.Licenses(); versions.DataSource=db.Versions(); parameters.DataSource=db.Parameters();
        UpdateMode();
    }
    private TabPage EmissionPage()
    {
        var p=Page("Emitir licença");
        var t=new TableLayoutPanel{Dock=DockStyle.Fill,ColumnCount=2,RowCount=10};
        t.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute,200));t.ColumnStyles.Add(new ColumnStyle(SizeType.Percent,100));
        for(int i=0;i<10;i++) t.RowStyles.Add(new RowStyle(i==2||i==3?SizeType.Absolute:i==8?SizeType.Percent:SizeType.AutoSize,i==2?90:i==3?112:i==8?100:0));
        void Row(int row,Control label,Control item){label.Margin=new Padding(3,8,3,3);t.Controls.Add(label,0,row);t.Controls.Add(item,1,row);}
        void Full(int row,Control item){t.Controls.Add(item,0,row);t.SetColumnSpan(item,2);}
        modality.Items.AddRange(["Primeira licença","Licença adicional","Licença temporária","Perpétua pessoal"]);
        modality.SelectedIndex=0;modality.SelectedIndexChanged+=(_,_)=>Safe(()=>{paid.Checked=false;UpdateMode();});
        Row(0,new Label{Text="Modalidade",AutoSize=true},modality);
        Row(1,new Label{Text="Preço",AutoSize=true},price);
        Row(2,requestLabel,request);Row(3,previousLabel,previous);
        Row(4,expiryLabel,expires);Full(5,Actions(paid,Btn("Gerar licença",()=>Safe(Generate))));
        Full(6,new Label{Text="Licença gerada",AutoSize=true,Font=new Font(Font,FontStyle.Bold)});
        Full(7,new Label{Text="Envie o arquivo ao cliente somente após confirmar o recebimento.",AutoSize=true});
        Full(8,output);
        copy.Click+=(_,_)=>Safe(()=>Clipboard.SetText(output.Text));save.Click+=(_,_)=>Safe(SaveLicense);
        Full(9,Actions(copy,save));
        p.Controls.Add(t);return p;
    }
    private void UpdateMode()
    {
        int mode=modality.SelectedIndex;
        bool commercial=mode is 0 or 1;
        request.Enabled=commercial;requestLabel.Enabled=commercial;
        previous.Enabled=mode==1;previousLabel.Enabled=previous.Enabled;
        expires.Enabled=mode==2;expiryLabel.Enabled=expires.Enabled;
        paid.Visible=commercial;
        try { shownPrice=commercial?db.Price(mode==1):null; }
        catch (Exception) { shownPrice=null; }
        price.Text=commercial?(shownPrice?.ToString("C",CultureInfo.GetCultureInfo("pt-BR"))??"Preço indisponível"):"Sem cobrança";
    }
    private void Generate()
    {
        if (modality.SelectedIndex is 0 or 1)
        {
            if(shownPrice is null)throw new InvalidOperationException("Preço indisponível.");
            SetOutput(db.IssueCommercial(crypto,request.Text,modality.SelectedIndex==1?previous.Text:null,paid.Checked,shownPrice.Value));
            paid.Checked=false;request.Clear();previous.Clear();
        }
        else
        {
            bool temp=modality.SelectedIndex==2;
            string uuid=temp?"LIBERADO":LicenseCrypto.LocalUuid();
            if(!temp && MessageBox.Show(this,"Gerar licença pessoal para a máquina "+uuid+"?","Confirmar",MessageBoxButtons.OKCancel)!=DialogResult.OK) return;
            SetOutput(db.IssueSpecial(crypto,temp,DateOnly.FromDateTime(expires.Value),uuid));
        }
        RefreshAll();
    }
    private void SetOutput(string value){output.Text=value;copy.Enabled=save.Enabled=true;}
    private void SaveLicense()
    {
        using var d=new SaveFileDialog{FileName="license.txt",DefaultExt="txt",Filter="Licença (*.txt)|*.txt",OverwritePrompt=true};
        if(d.ShowDialog(this)==DialogResult.OK)File.WriteAllText(d.FileName,output.Text,new UTF8Encoding(false));
    }
    private TabPage ConsultPage()
    {
        var p=Page("Consultar / Reemitir");
        var bar=Actions(Btn("Atualizar",()=>Safe(RefreshAll)),Btn("Reemitir na versão atual",()=>Safe(()=>{
            var r=Selected(licenses);
            SetOutput(db.Reissue(crypto,Convert.ToString(r["UniqueId"])!,Convert.ToInt32(r["Sequence"])));
            tabs.SelectedIndex=0;
        })));
        LayoutGrid(p,licenses,bar);return p;
    }
    private TabPage VersionsPage()
    {
        var p=Page("Versões");
        var bar=Actions(Btn("Incluir",()=>Safe(()=>{
            var value=Ask("Nova versão","",25);if(value!=null){db.SaveVersion(null,value);RefreshAll();}
        })),Btn("Alterar",()=>Safe(()=>{
            var r=Selected(versions);if(Convert.ToInt64(r["IsUsed"])!=0)throw new InvalidOperationException("Versão já utilizada.");
            var value=Ask("Alterar versão",Convert.ToString(r["Version"])!,25);
            if(value!=null){db.SaveVersion(Convert.ToInt64(r["Id"]),value);RefreshAll();}
        })),Btn("Excluir",()=>Safe(()=>{
            var r=Selected(versions);
            if(Convert.ToInt64(r["IsUsed"])!=0)throw new InvalidOperationException("Versão já utilizada.");
            if(MessageBox.Show(this,"Excluir a versão selecionada?","Confirmar",MessageBoxButtons.YesNo)==DialogResult.Yes)
            {db.DeleteVersion(Convert.ToInt64(r["Id"]));RefreshAll();}
        })));
        LayoutGrid(p,versions,bar);return p;
    }
    private TabPage ParametersPage()
    {
        var p=Page("Parâmetros");
        var bar=Actions(Btn("Editar valor",()=>Safe(EditParameter)),Btn("Atualizar",()=>Safe(RefreshAll)));
        LayoutGrid(p,parameters,bar);return p;
    }
    private static void LayoutGrid(TabPage p,DataGridView grid,FlowLayoutPanel bar)
    {
        var t=new TableLayoutPanel{Dock=DockStyle.Fill,ColumnCount=1,RowCount=2};
        t.RowStyles.Add(new RowStyle(SizeType.AutoSize));t.RowStyles.Add(new RowStyle(SizeType.Percent,100));
        t.Controls.Add(bar,0,0);t.Controls.Add(grid,0,1);p.Controls.Add(t);
    }
    private static DataRow Selected(DataGridView grid)=>grid.CurrentRow?.DataBoundItem is DataRowView v?v.Row:throw new InvalidOperationException("Selecione um registro.");
    private void EditParameter()
    {
        var r=Selected(parameters);string type=(string)r["Type"],value=(string)r["Value"],name=(string)r["Name"];
        var ci=CultureInfo.InvariantCulture;
        Control field;Func<string> get;
        switch(type)
        {
            case "numeric":
                var number=new NumericUpDown{Minimum=-100000000000000000000m,Maximum=100000000000000000000m,DecimalPlaces=8,ThousandsSeparator=true,Dock=DockStyle.Fill};
                number.Value=decimal.Parse(value,NumberStyles.AllowLeadingSign|NumberStyles.AllowDecimalPoint,ci);
                get=()=>number.Value.ToString("G29",ci);field=number;break;
            case "boolean":
                var check=new CheckBox{Checked=value=="1",Text="Ativado",AutoSize=true};get=()=>check.Checked?"1":"0";field=check;break;
            case "date":case "time":case "datetime":
                var picker=new DateTimePicker{Format=DateTimePickerFormat.Custom,CustomFormat=type=="date"?"dd/MM/yyyy":type=="time"?"HH:mm:ss":"dd/MM/yyyy HH:mm:ss",ShowUpDown=type=="time",Dock=DockStyle.Fill};
                picker.Value=type=="time"?DateTime.Today.Add(TimeOnly.ParseExact(value,"HH:mm:ss",ci).ToTimeSpan()):DateTime.ParseExact(value,type=="date"?"yyyy-MM-dd":"yyyy-MM-dd HH:mm:ss",ci);
                get=()=>picker.Value.ToString(type=="date"?"yyyy-MM-dd":type=="time"?"HH:mm:ss":"yyyy-MM-dd HH:mm:ss",ci);field=picker;break;
            default:
                var box=new TextBox{Text=value,Dock=DockStyle.Fill};get=()=>box.Text;field=box;break;
        }
        if(EditDialog(name,field)==DialogResult.OK){db.UpdateParameter(Convert.ToInt64(r["Id"]),get());RefreshAll();}
    }
    private string? Ask(string title,string value,int max)
    {
        var b=new TextBox{Text=value,MaxLength=max,Dock=DockStyle.Fill};
        return EditDialog(title,b)==DialogResult.OK?b.Text:null;
    }
    private DialogResult EditDialog(string title,Control field)
    {
        using var d=new Form{Text=title,Font=Font,StartPosition=FormStartPosition.CenterParent,FormBorderStyle=FormBorderStyle.FixedDialog,MaximizeBox=false,MinimizeBox=false,ClientSize=new Size(470,110)};
        var layout=new TableLayoutPanel{Dock=DockStyle.Fill,Padding=new Padding(12),ColumnCount=1,RowCount=2};
        layout.RowStyles.Add(new RowStyle(SizeType.Percent,100));layout.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        var ok=new Button{Text="OK",DialogResult=DialogResult.OK,AutoSize=true};var cancel=new Button{Text="Cancelar",DialogResult=DialogResult.Cancel,AutoSize=true};
        layout.Controls.Add(field,0,0);layout.Controls.Add(Actions(ok,cancel),0,1);d.Controls.Add(layout);d.AcceptButton=ok;d.CancelButton=cancel;
        return d.ShowDialog(this);
    }
    private TabPage ToolsPage()
    {
        var p=Page("Ferramentas");
        var panel=new FlowLayoutPanel{Dock=DockStyle.Fill,FlowDirection=FlowDirection.TopDown,WrapContents=false,AutoScroll=true};
        panel.Controls.Add(new Label{Text="Identificação desta máquina",AutoSize=true,Font=new Font(Font,FontStyle.Bold)});
        panel.Controls.Add(Btn("Copiar código desta máquina",()=>Safe(()=>{
            Clipboard.SetText(LicenseContract.EncodeRequest(LicenseCrypto.LocalUuid()));MessageBox.Show(this,"Código copiado.","WORDEX");
        })));
        panel.Controls.Add(new Label{Text="Integração posterior da API",AutoSize=true,Margin=new Padding(3,22,3,6),Font=new Font(Font,FontStyle.Bold)});
        panel.Controls.Add(Btn("Exportar material do verificador",()=>Safe(()=>{
            using var d=new SaveFileDialog{FileName="verifier-material.json",Filter="JSON (*.json)|*.json",OverwritePrompt=true};
            if(d.ShowDialog(this)==DialogResult.OK)File.WriteAllText(d.FileName,crypto.VerifierJson(),new UTF8Encoding(false));
        })));
        panel.Controls.Add(new Label{Text="Nunca distribua o banco licenses.db nem o arquivo privado issuer.keys.\nO material exportado deve ser incorporado ao executável da API.",AutoSize=true,Margin=new Padding(3,12,3,3)});
        p.Controls.Add(panel);return p;
    }
}
