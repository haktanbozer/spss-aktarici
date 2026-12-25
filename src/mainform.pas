{ Ana pencere. Denetimler kodla kurulur; .lfm dosyası yoktur. }
unit mainform;

{$mode objfpc}{$H+}{$codepage utf8}

interface

uses
  Classes, SysUtils, Forms, Controls, StdCtrls, ExtCtrls, ComCtrls, Grids, Spin,
  Dialogs, Graphics, LCLIntf, CheckLst, ButtonPanel, LCLType, sssheet, ssanalyze, sssyntax;

type
  TMainForm = class(TForm)
  private
    FFile: string;
    FSheet: TSheet;
    FAnalysis: TAnalysis;
    FNames: TStringList;
    FOldWindows: string;
    FLoading, FDirty: Boolean;
    FShown: TVariable; { sağdaki tabloda gösterilen }
    FShownHeader, FShownSheet: Integer;
    lblFile, lblValues, lblHint: TLabel;
    btnOpen, btnBook, btnSave, btnAddCode, btnCopyLabels: TButton;
    cbSheet, cbSpss: TComboBox;
    seHeader: TSpinEdit;
    chkGetData, chkReport: TCheckBox;
    pnlTop, pnlNotice, pnlWork, pnlValues, pnlValueButtons, pnlEmpty: TPanel;
    gridVars, gridValues, gridData: TStringGrid;
    pages: TPageControl;
    memoWarn, memoSyntax: TMemo;
    procedure BuildTop;
    procedure BuildNotice;
    procedure BuildWork;
    function AddColumn(G: TStringGrid; const Title: string; W: Integer; const Picks: string;
      Locked: Boolean): TGridColumn;
    function AddLabel(P: TWinControl; const AText: string; X, Y: Integer): TLabel;
    function Current: TVariable;
    function OkToDiscard: Boolean;
    function ActionText(V: TVariable): string;
    function TypeText(V: TVariable): string;
    procedure LoadFile(const AFile: string; SheetIndex: Integer; NewFile: Boolean);
    function CellText(V: TVariable; ACol: Integer): string;
    procedure ApplyVar(ACol, ARow: Integer; const NewValue: string);
    function ApplyValue(ACol, ARow: Integer; const NewValue: string): Boolean;
    procedure CommitEdits;
    procedure CommitValues;
    procedure ShowVars;
    procedure ShowRow(Row: Integer);
    procedure ShowValues;
    procedure ShowWarnings;
    procedure RefreshPage;
    procedure Changed;
    procedure OpenClick(Sender: TObject);
    procedure BookClick(Sender: TObject);
    procedure SaveClick(Sender: TObject);
    procedure SheetChange(Sender: TObject);
    procedure OptionChange(Sender: TObject);
    procedure PageChange(Sender: TObject);
    procedure NoticeClose(Sender: TObject);
    procedure DropFiles(Sender: TObject; const FileNames: array of string);
    procedure VarSelection(Sender: TObject; ACol, ARow: Integer);
    procedure VarEditor(Sender: TObject; ACol, ARow: Integer; var Editor: TWinControl);
    procedure VarValidate(Sender: TObject; ACol, ARow: Integer; const OldValue: string;
      var NewValue: string);
    procedure VarColor(Sender: TObject; ACol, ARow: Integer; AState: TGridDrawState);
    procedure VarMouseUp(Sender: TObject; Button: TMouseButton; Shift: TShiftState; X, Y: Integer);
    procedure PickDone(Sender: TObject);
    procedure ValueValidate(Sender: TObject; ACol, ARow: Integer; const OldValue: string;
      var NewValue: string);
    procedure AddCodeClick(Sender: TObject);
    procedure CopyLabelsClick(Sender: TObject);
    procedure CloseAsk(Sender: TObject; var CanClose: Boolean);
    procedure AppError(Sender: TObject; E: Exception);
  public
    constructor Create(AOwner: TComponent); override;
    destructor Destroy; override;
    procedure OpenFile(const AFile: string);
  end;

var
  Main: TMainForm;

implementation

uses
  {$ifdef windows}Windows, ShellApi,{$endif} LazFileUtils, LazUTF8, sstext, ssload, sscodebook, ssexport;

const
  AppTitle = 'SPSS Aktarıcı';
  AppVersion = '1.0.0'; { SpssAktarici.lpi ile aynı olmalı }
  cName = 1;
  cCaption = 2;
  cType = 3;
  cLevel = 4;
  cAction = 5;
  cPersonal = 6;
  LevelNames: array[TLevel] of string = ('Nominal', 'Ordinal', 'Scale');
  actKeep = 'Al';
  actDrop = 'Çıkar';
  actAlias = 'Takma kod';
  tyCoded = 'Kodlu';
  tyText = 'Metin';
  tyNumber = 'Sayı';
  PreviewRows = 50;

{ QuestionDlg düğme yazılarını yalnızca AnsiString olarak kabul eder; Türkçe
  harfli sabitler UnicodeString sayıldığı için önce string değişkene alınır. }
procedure Say(const Msg: string; Kind: TMsgDlgType);
var
  Ok: string;
begin
  Ok := 'Tamam';
  QuestionDlg(AppTitle, Msg, Kind, [mrOK, Ok, 'IsDefault', 'IsCancel'], 0);
end;

{ Güvenli seçenek (No) varsayılandır; Esc de onu seçer. }
function Ask(const Msg, Yes, No: string; Kind: TMsgDlgType): Boolean;
begin
  Result := QuestionDlg(AppTitle, Msg, Kind,
    [mrYes, Yes, mrNo, No, 'IsDefault', 'IsCancel'], 0) = mrYes;
end;

{ Güvenlik güncellemesi almayan Windows'larda gösterilecek not; yoksa boş. }
function OldWindowsNotice: string;
{$ifdef windows}
type
  TRtlGetVersion = function(var Info: TOSVersionInfoW): LongInt; stdcall;
var
  Fn: TRtlGetVersion;
  Info: TOSVersionInfoW;
begin
  Result := '';
  { GetVersionEx yeni Windows'larda gerçek sürümü söylemeyebilir. }
  Pointer(Fn) := GetProcAddress(GetModuleHandle('ntdll.dll'), 'RtlGetVersion');
  if Fn = nil then
    Exit;
  FillChar(Info, SizeOf(Info), 0);
  Info.dwOSVersionInfoSize := SizeOf(Info);
  if Fn(Info) <> 0 then
    Exit;
  if Info.dwMajorVersion < 10 then
    Result := 'Bu Windows sürümü artık güvenlik güncellemesi almıyor. Kişisel veri içeren '
      + 'dosyaları güncel bir bilgisayarda işlemen daha güvenli olur.'
  else if Info.dwBuildNumber < 22000 then
    Result := 'Windows 10''un normal desteği Ekim 2025''te bitti. Genişletilmiş güvenlik '
      + 'güncellemesi (ESU) almıyorsan kişisel verileri güncel bir bilgisayarda işle.';
end;
{$else}
begin
  Result := '';
end;
{$endif}

constructor TMainForm.Create(AOwner: TComponent);
begin
  inherited CreateNew(AOwner);
  FNames := TStringList.Create;
  FOldWindows := OldWindowsNotice;
  Caption := AppTitle + ' ' + AppVersion;
  SetBounds(0, 0, 1080, 700);
  Constraints.MinWidth := 760;
  Constraints.MinHeight := 480;
  Position := poScreenCenter;
  AllowDropFiles := True;
  OnDropFiles := @DropFiles;
  OnCloseQuery := @CloseAsk;
  Application.OnException := @AppError;
  BuildTop;
  BuildNotice;
  BuildWork;
  if Screen.PixelsPerInch <> 96 then
    AutoAdjustLayout(lapAutoAdjustForDPI, 96, Screen.PixelsPerInch, Width,
      MulDiv(Width, Screen.PixelsPerInch, 96));
end;

destructor TMainForm.Destroy;
begin
  FAnalysis.Free;
  FSheet.Free;
  FNames.Free;
  inherited Destroy;
end;

function TMainForm.AddLabel(P: TWinControl; const AText: string; X, Y: Integer): TLabel;
begin
  Result := TLabel.Create(Self);
  Result.Parent := P;
  Result.Caption := AText;
  Result.Left := X;
  Result.Top := Y;
end;

procedure TMainForm.BuildTop;
begin
  pnlTop := TPanel.Create(Self);
  pnlTop.Parent := Self;
  pnlTop.Align := alTop;
  pnlTop.Height := 82;
  pnlTop.BevelOuter := bvNone;

  btnOpen := TButton.Create(Self);
  btnOpen.Parent := pnlTop;
  btnOpen.SetBounds(10, 10, 110, 28);
  btnOpen.Caption := '&Dosya aç...';
  btnOpen.OnClick := @OpenClick;

  lblFile := AddLabel(pnlTop, 'Henüz dosya açılmadı', 132, 16);

  btnSave := TButton.Create(Self);
  btnSave.Parent := pnlTop;
  btnSave.SetBounds(pnlTop.Width - 170, 10, 160, 28);
  btnSave.Anchors := [akTop, akRight];
  btnSave.Caption := 'SPSS için &kaydet...';
  btnSave.Enabled := False;
  btnSave.OnClick := @SaveClick;

  btnBook := TButton.Create(Self);
  btnBook.Parent := pnlTop;
  btnBook.SetBounds(pnlTop.Width - 312, 10, 134, 28);
  btnBook.Anchors := [akTop, akRight];
  btnBook.Caption := 'Kod kitabı seç...';
  btnBook.Hint := 'Etiketleri ve kodları başka bir Excel dosyasındaki kod kitabından alır';
  btnBook.ShowHint := True;
  btnBook.Enabled := False;
  btnBook.OnClick := @BookClick;

  AddLabel(pnlTop, 'Sayfa:', 10, 52);
  cbSheet := TComboBox.Create(Self);
  cbSheet.Parent := pnlTop;
  cbSheet.SetBounds(54, 48, 170, 24);
  cbSheet.Style := csDropDownList;
  cbSheet.Enabled := False;
  cbSheet.OnChange := @SheetChange;

  AddLabel(pnlTop, 'Başlık satırı:', 240, 52);
  seHeader := TSpinEdit.Create(Self);
  seHeader.Parent := pnlTop;
  seHeader.SetBounds(318, 48, 56, 24);
  seHeader.MinValue := 1;
  seHeader.MaxValue := 1000;
  seHeader.Value := 1;
  seHeader.Enabled := False;
  seHeader.OnChange := @SheetChange;

  AddLabel(pnlTop, 'SPSS sürümü:', 390, 52);
  cbSpss := TComboBox.Create(Self);
  cbSpss.Parent := pnlTop;
  cbSpss.SetBounds(474, 48, 100, 24);
  cbSpss.Style := csDropDownList;
  cbSpss.Items.Add('21 - 32');
  cbSpss.Items.Add('20');
  cbSpss.ItemIndex := 0;
  cbSpss.OnChange := @OptionChange;

  chkGetData := TCheckBox.Create(Self);
  chkGetData.Parent := pnlTop;
  chkGetData.Left := 592;
  chkGetData.Top := 50;
  chkGetData.Caption := 'Syntax veriyi de açsın';
  chkGetData.Checked := True;
  chkGetData.OnChange := @OptionChange;

  chkReport := TCheckBox.Create(Self);
  chkReport.Parent := pnlTop;
  chkReport.Left := 756;
  chkReport.Top := 50;
  chkReport.Caption := 'KVKK işlem raporu yaz';
end;

procedure TMainForm.BuildNotice;
var
  L: TLabel;
  B: TButton;
begin
  if FOldWindows = '' then
    Exit;
  pnlNotice := TPanel.Create(Self);
  pnlNotice.Parent := Self;
  pnlNotice.Top := pnlTop.Height + 1;
  pnlNotice.Align := alTop;
  pnlNotice.Height := 44;
  pnlNotice.BevelOuter := bvNone;
  pnlNotice.ParentBackground := False;
  pnlNotice.Color := $00CCF2FF;
  B := TButton.Create(Self);
  B.Parent := pnlNotice;
  B.Align := alRight;
  B.BorderSpacing.Around := 8;
  B.Width := 70;
  B.Caption := 'Kapat';
  B.OnClick := @NoticeClose;
  L := AddLabel(pnlNotice, FOldWindows, 0, 0);
  L.Align := alClient;
  L.BorderSpacing.Left := 10;
  L.WordWrap := True;
  L.Layout := tlCenter;
  L.Font.Color := clBlack;
end;

function TMainForm.AddColumn(G: TStringGrid; const Title: string; W: Integer;
  const Picks: string; Locked: Boolean): TGridColumn;
begin
  Result := G.Columns.Add;
  Result.Title.Caption := Title;
  Result.Width := W;
  Result.ReadOnly := Locked;
  if Picks <> '' then
  begin
    Result.ButtonStyle := cbsPickList;
    Result.PickList.CommaText := Picks;
  end;
end;

procedure TMainForm.BuildWork;
var
  Split: TSplitter;

  function NewPage(const Title: string): TTabSheet;
  begin
    Result := pages.AddTabSheet;
    Result.Caption := Title;
  end;

  function NewMemo(P: TWinControl): TMemo;
  begin
    Result := TMemo.Create(Self);
    Result.Parent := P;
    Result.Align := alClient;
    Result.ReadOnly := True;
    Result.ScrollBars := ssAutoBoth;
  end;

begin
  pnlEmpty := TPanel.Create(Self);
  pnlEmpty.Parent := Self;
  pnlEmpty.Align := alClient;
  pnlEmpty.BevelOuter := bvNone;
  pnlEmpty.Caption := 'Excel ya da CSV dosyasını buraya sürükle veya "Dosya aç"a bas.';

  pnlWork := TPanel.Create(Self);
  pnlWork.Parent := Self;
  pnlWork.Align := alClient;
  pnlWork.BevelOuter := bvNone;
  pnlWork.Visible := False;

  pages := TPageControl.Create(Self);
  pages.Parent := pnlWork;
  pages.Align := alBottom;
  pages.Height := 210;
  memoWarn := NewMemo(NewPage('Kontrol et'));
  memoWarn.WordWrap := True;
  memoWarn.ScrollBars := ssAutoVertical;
  memoSyntax := NewMemo(NewPage('Syntax'));
  memoSyntax.WordWrap := False;
  memoSyntax.Font.Name := 'Courier New';
  gridData := TStringGrid.Create(Self);
  gridData.Parent := NewPage('SPSS''e gidecek veri');
  gridData.Align := alClient;
  gridData.Options := gridData.Options - [goEditing] + [goColSizing, goThumbTracking];
  pages.ActivePageIndex := 0;
  pages.OnChange := @PageChange;

  Split := TSplitter.Create(Self);
  Split.Parent := pnlWork;
  Split.Align := alBottom;
  Split.Top := pages.Top - 1;

  pnlValues := TPanel.Create(Self);
  pnlValues.Parent := pnlWork;
  pnlValues.Align := alRight;
  pnlValues.Width := 320;
  pnlValues.BevelOuter := bvNone;
  lblValues := AddLabel(pnlValues, '', 0, 0);
  lblValues.Align := alTop;
  lblValues.BorderSpacing.Around := 6;
  lblValues.Font.Style := [fsBold];
  lblHint := AddLabel(pnlValues, '', 0, 30);
  lblHint.Align := alTop;
  lblHint.BorderSpacing.Left := 6;
  lblHint.BorderSpacing.Right := 6;
  lblHint.BorderSpacing.Bottom := 6;
  lblHint.WordWrap := True;
  { sabit yükseklik: seçim değişince tablo zıplamasın }
  lblHint.AutoSize := False;
  lblHint.Height := 48;

  pnlValueButtons := TPanel.Create(Self);
  pnlValueButtons.Parent := pnlValues;
  pnlValueButtons.Align := alBottom;
  pnlValueButtons.Height := 38;
  pnlValueButtons.BevelOuter := bvNone;
  btnAddCode := TButton.Create(Self);
  btnAddCode.Parent := pnlValueButtons;
  btnAddCode.SetBounds(6, 5, 90, 28);
  btnAddCode.Caption := 'Kod ekle';
  btnAddCode.OnClick := @AddCodeClick;
  btnCopyLabels := TButton.Create(Self);
  btnCopyLabels.Parent := pnlValueButtons;
  btnCopyLabels.SetBounds(102, 5, 212, 28);
  btnCopyLabels.Caption := 'Etiketleri başka sütunlara uygula...';
  btnCopyLabels.OnClick := @CopyLabelsClick;

  gridValues := TStringGrid.Create(Self);
  gridValues.Parent := pnlValues;
  gridValues.Align := alClient;
  gridValues.FixedCols := 0;
  gridValues.RowCount := 1;
  AddColumn(gridValues, 'Excel''de', 110, '', True);
  AddColumn(gridValues, 'Kod', 50, '', False);
  AddColumn(gridValues, 'Etiket', 140, '', False);
  gridValues.Options := gridValues.Options + [goEditing, goColSizing, goThumbTracking];
  gridValues.OnValidateEntry := @ValueValidate;

  Split := TSplitter.Create(Self);
  Split.Parent := pnlWork;
  Split.Align := alRight;
  Split.Left := pnlValues.Left - 1;

  gridVars := TStringGrid.Create(Self);
  gridVars.Parent := pnlWork;
  gridVars.Align := alClient;
  gridVars.FixedCols := 1;
  gridVars.RowCount := 1;
  gridVars.ColWidths[0] := 30;
  AddColumn(gridVars, 'SPSS adı', 130, '', False);
  AddColumn(gridVars, 'Etiket (soru metni)', 180, '', False);
  AddColumn(gridVars, 'Tür', 62, tyCoded + ',' + tyText + ',' + tyNumber, False);
  AddColumn(gridVars, 'Ölçüm', 72, 'Nominal,Ordinal,Scale', False);
  AddColumn(gridVars, 'İşlem', 86, actKeep + ',' + actDrop + ',"' + actAlias + '"', False);
  AddColumn(gridVars, 'KVKK uyarısı', 190, '', True);
  gridVars.Options := gridVars.Options + [goEditing, goColSizing, goThumbTracking];
  gridVars.OnSelection := @VarSelection;
  gridVars.OnSelectEditor := @VarEditor;
  gridVars.OnValidateEntry := @VarValidate;
  gridVars.OnPrepareCanvas := @VarColor;
  gridVars.OnPickListSelect := @PickDone;
  gridVars.OnMouseUp := @VarMouseUp;
end;

function TMainForm.Current: TVariable;
begin
  Result := nil;
  if (FAnalysis <> nil) and (gridVars.Row >= 1) and (gridVars.Row <= FAnalysis.Count) then
    Result := FAnalysis[gridVars.Row - 1];
end;

function TMainForm.OkToDiscard: Boolean;
begin
  Result := not FDirty or Ask('Yaptığın düzenlemeler kaybolacak. Devam edilsin mi?',
    'Devam et', 'Vazgeç', mtConfirmation);
end;

procedure TMainForm.OpenFile(const AFile: string);
begin
  CommitEdits;
  if OkToDiscard then
    LoadFile(ExpandFileNameUTF8(AFile), 0, True);
end;

{ Yeni dosya okunamazsa ekrandaki dosya olduğu gibi kalır. }
procedure TMainForm.LoadFile(const AFile: string; SheetIndex: Integer; NewFile: Boolean);
var
  NewSheet: TSheet;
  NewAnalysis: TAnalysis;
  Names: TStringList;
  Wanted: string;
  Header: Integer;
begin
  NewSheet := nil;
  NewAnalysis := nil;
  Names := TStringList.Create;
  FLoading := True;
  Screen.Cursor := crHourGlass;
  try
    { Yeni dosya veya sayfada başlık satırını çözümleyici bulur. }
    if NewFile or (SheetIndex <> FShownSheet) then
      Header := 0
    else
      Header := seHeader.Value;
    try
      Wanted := '';
      if not NewFile and (SheetIndex >= 0) and (SheetIndex < FNames.Count) then
        Wanted := FNames[SheetIndex];
      NewSheet := LoadSheet(AFile, Wanted, Names);
      NewAnalysis := TAnalysis.Create(NewSheet, Header - 1);
    except
      on E: EUserError do
      begin
        NewSheet.Free;
        { İlk sayfası boş olan dosyada kullanıcı başka sayfa seçebilsin. }
        if NewFile and (Names.Count > 1) and (NewSheet <> nil) then
        begin
          FShown := nil;
          FreeAndNil(FAnalysis);
          FreeAndNil(FSheet);
          FFile := AFile;
          FNames.Assign(Names);
          cbSheet.Items.Assign(Names);
          cbSheet.ItemIndex := 0;
          cbSheet.Enabled := True;
          seHeader.Value := 1;
          seHeader.Enabled := True;
          FShownSheet := 0;
          FShownHeader := 1;
          FDirty := False;
          btnSave.Enabled := False;
          btnBook.Enabled := False;
          pnlWork.Visible := False;
          pnlEmpty.Visible := True;
          lblFile.Caption := ExtractFileName(AFile);
        end
        else
        begin
          cbSheet.ItemIndex := FShownSheet;
          if FFile <> '' then
            seHeader.Value := FShownHeader;
        end;
        Screen.Cursor := crDefault;
        Say(E.Message, mtError);
        Exit;
      end;
    end;
    try
      ApplyCodebook(NewAnalysis, AFile, Names);
    except
      on E: EUserError do
        NewAnalysis.Warnings.Insert(0, 'Kod kitabı okunamadı: ' + E.Message);
    end;
    FShown := nil;
    FreeAndNil(FAnalysis);
    FreeAndNil(FSheet);
    FSheet := NewSheet;
    FAnalysis := NewAnalysis;
    FFile := AFile;
    FNames.Assign(Names);
    if NewFile then
    begin
      cbSheet.Items.Assign(Names);
      cbSheet.ItemIndex := 0;
    end;
    seHeader.Value := FAnalysis.HeaderRow + 1;
    FShownSheet := cbSheet.ItemIndex;
    FShownHeader := seHeader.Value;
    cbSheet.Enabled := Names.Count > 1;
    seHeader.Enabled := True;
    btnSave.Enabled := True;
    btnBook.Enabled := True;
    FDirty := False;
    lblFile.Caption := Format('%s  (%d kayıt, %d sütun)',
      [ExtractFileName(AFile), FAnalysis.CaseCount, FAnalysis.Count]);
    pnlEmpty.Visible := False;
    pnlWork.Visible := True;
    ShowVars;
  finally
    Names.Free;
    FLoading := False;
    Screen.Cursor := crDefault;
  end;
  ShowValues;
  ShowWarnings;
  RefreshPage;
end;

function TMainForm.ActionText(V: TVariable): string;
begin
  if not V.Included then
    Result := actDrop
  else if V.Pseudonym then
    Result := actAlias
  else
    Result := actKeep;
end;

function TMainForm.TypeText(V: TVariable): string;
begin
  case V.OutType of
    vtString: Result := tyText;
    vtDate: Result := 'Tarih';
    vtTime: Result := 'Saat';
  else
    Result := tyNumber;
    if V.TextCoded then
      Result := tyCoded;
  end;
end;

{ Ayarın tabloda görünmesi gereken hali. }
function TMainForm.CellText(V: TVariable; ACol: Integer): string;
begin
  case ACol of
    cName: Result := V.Name;
    cCaption: Result := V.Caption;
    cType: Result := TypeText(V);
    cLevel: Result := LevelNames[V.OutLevel];
    cAction: Result := ActionText(V);
    cPersonal: Result := V.Personal;
  else
    Result := '';
  end;
end;

procedure TMainForm.ShowRow(Row: Integer);
var
  C: Integer;
begin
  gridVars.Cells[0, Row] := IntToStr(Row);
  for C := cName to cPersonal do
    gridVars.Cells[C, Row] := CellText(FAnalysis[Row - 1], C);
end;

procedure TMainForm.ShowVars;
var
  I: Integer;
begin
  gridVars.EditorMode := False;
  gridVars.RowCount := FAnalysis.Count + 1;
  for I := 1 to FAnalysis.Count do
    ShowRow(I);
  gridVars.Row := 1;
  gridVars.Col := cName;
end;

procedure TMainForm.ShowValues;
var
  V: TVariable;
  I: Integer;
begin
  CommitValues;
  V := Current;
  FShown := V;
  if V = nil then
    Exit;
  lblValues.Caption := V.Name;
  btnAddCode.Enabled := V.Included and (V.OutType = vtNumber) and not V.TextCoded;
  btnCopyLabels.Enabled := btnAddCode.Enabled and V.HasLabels;
  if not V.Included then
    lblHint.Caption := 'Bu sütun çıktılara yazılmayacak.'
  else if V.Pseudonym then
    lblHint.Caption := 'Değerlerin yerine K00001 gibi takma kod yazılacak. Aynı değer aynı kodu alır.'
  else if V.TextCoded then
    lblHint.Caption := 'Kodları ve etiketleri değiştirebilirsin. İki cevabı birleştirmek için aynı kodu ver.'
  else if V.OutType = vtNumber then
    lblHint.Caption := 'Sayılar birer kodsa anlamlarını Etiket sütununa yaz. Miktarsa boş bırak.'
  else
    lblHint.Caption := 'Bu tür sütunda değer etiketi olmaz.';
  if not V.Included or (V.OutType <> vtNumber) then
    gridValues.RowCount := 1
  else
  begin
    gridValues.RowCount := Length(V.Labels) + 1;
    for I := 0 to High(V.Labels) do
    begin
      gridValues.Cells[0, I + 1] := V.Labels[I].Source;
      gridValues.Cells[1, I + 1] := IntToStr(V.Labels[I].Code);
      gridValues.Cells[2, I + 1] := V.Labels[I].Caption;
    end;
  end;
end;

procedure TMainForm.ShowWarnings;
var
  I, N: Integer;
begin
  memoWarn.Lines.BeginUpdate;
  try
    memoWarn.Clear;
    N := 0;
    for I := 0 to FAnalysis.Count - 1 do
      if (FAnalysis[I].Personal <> '') and (ActionText(FAnalysis[I]) = actKeep) then
        Inc(N);
    if N > 0 then
      memoWarn.Lines.Add(Format('- KVKK: %d sütunda kişisel veri olabilir. Analizde gerekmiyorsa '
        + 'İşlem sütunundan "Çıkar" ya da "Takma kod" seç.', [N]));
    for I := 0 to FAnalysis.Count - 1 do
      with FAnalysis[I] do
        if Included and not Pseudonym and (Length(Labels) > 0) and not HasLabels then
          memoWarn.Lines.Add('- ' + Name + ': sayı kodları var. Anlamlarını sağdaki tabloya yaz.');
    for I := 0 to FAnalysis.Warnings.Count - 1 do
      memoWarn.Lines.Add('- ' + FAnalysis.Warnings[I]);
    for I := 0 to FSheet.Notes.Count - 1 do
      memoWarn.Lines.Add('- ' + FSheet.Notes[I]);
    if memoWarn.Lines.Count = 0 then
      memoWarn.Lines.Add('Sorun bulunmadı. Ölçüm düzeyleri tahmindir, yine de göz at.');
    memoWarn.SelStart := 0;
  finally
    memoWarn.Lines.EndUpdate;
  end;
end;

{ Yalnızca açık olan sekmeyi günceller. }
procedure TMainForm.RefreshPage;
var
  Opt: TSyntaxOptions;
  Dummy: TStringList;
  S: RawByteString;
  I, R, C, Row: Integer;
  Cell: TCell;
begin
  if FAnalysis = nil then
    Exit;
  case pages.ActivePageIndex of
    1:
      begin
        Opt.Legacy := cbSpss.ItemIndex = 1;
        Opt.DataFile := '';
        if chkGetData.Checked then
          Opt.DataFile := ChangeFileExt(FFile, '') + '_kodlu.xlsx';
        Dummy := TStringList.Create;
        try
          S := BuildSyntax(FAnalysis, Opt, Dummy);
        finally
          Dummy.Free;
        end;
        if Opt.Legacy then
          memoSyntax.Text := Cp1254ToUtf8(S)
        else
          memoSyntax.Text := RawToString(Copy(S, 4, MaxInt));
      end;
    2:
      begin
        gridData.BeginUpdate;
        try
          gridData.Clear;
          if FAnalysis.IncludedCount = 0 then
            Exit;
          gridData.ColCount := FAnalysis.IncludedCount + 1;
          gridData.RowCount := 1;
          gridData.FixedCols := 1;
          gridData.FixedRows := 1;
          gridData.ColWidths[0] := 40;
          C := 0;
          for I := 0 to FAnalysis.Count - 1 do
          begin
            if not FAnalysis[I].Included then
              Continue;
            Inc(C);
            gridData.Cells[C, 0] := FAnalysis[I].Name;
            gridData.ColWidths[C] := 110;
            Row := 0;
            for R := FAnalysis.HeaderRow + 1 to FSheet.RowCount - 1 do
            begin
              if FSheet.RowIsEmpty(R) then
                Continue;
              Inc(Row);
              if Row > PreviewRows then
                Break;
              if Row >= gridData.RowCount then
                gridData.RowCount := Row + 1;
              gridData.Cells[0, Row] := IntToStr(Row);
              Cell := FAnalysis.Value(FAnalysis[I], R);
              case Cell.Kind of
                ckText: gridData.Cells[C, Row] := Cell.Text;
                ckDate:
                  if FAnalysis[I].VarType = vtTime then
                    gridData.Cells[C, Row] := FormatDateTime('hh":"nn', Cell.Num)
                  else
                    gridData.Cells[C, Row] := FormatDateTime('dd"."mm"."yyyy', Cell.Num);
                ckEmpty: gridData.Cells[C, Row] := '';
              else
                gridData.Cells[C, Row] := NumToStr(Cell.Num);
              end;
            end;
          end;
        finally
          gridData.EndUpdate;
        end;
      end;
  end;
end;

procedure TMainForm.Changed;
begin
  FDirty := True;
  ShowWarnings;
  RefreshPage;
end;

procedure TMainForm.OpenClick(Sender: TObject);
var
  D: TOpenDialog;
begin
  D := TOpenDialog.Create(Self);
  try
    D.Title := 'Excel veya CSV dosyası seç';
    D.Filter := 'Excel ve CSV|*.xlsx;*.xlsm;*.xls;*.csv;*.txt|Bütün dosyalar|*.*';
    D.Options := D.Options + [ofFileMustExist];
    if D.Execute then
      OpenFile(D.FileName);
  finally
    D.Free;
  end;
end;

procedure TMainForm.BookClick(Sender: TObject);
var
  D: TOpenDialog;
  I: Integer;
begin
  CommitEdits;
  D := TOpenDialog.Create(Self);
  try
    D.Title := 'Kod kitabının olduğu Excel dosyasını seç';
    D.Filter := 'Excel|*.xlsx;*.xlsm;*.xls';
    D.Options := D.Options + [ofFileMustExist];
    if not D.Execute then
      Exit;
    FShown := nil; { etiketler değişecek; tablodaki eski değerler geri yazılmasın }
    try
      ApplyCodebookFile(FAnalysis, D.FileName);
    finally
      FLoading := True;
      for I := 1 to FAnalysis.Count do
        ShowRow(I);
      FLoading := False;
      ShowValues;
    end;
    Changed;
  finally
    D.Free;
  end;
end;

procedure TMainForm.DropFiles(Sender: TObject; const FileNames: array of string);
begin
  if Length(FileNames) > 0 then
    OpenFile(FileNames[0]);
end;

procedure TMainForm.SheetChange(Sender: TObject);
begin
  if FLoading or (FFile = '') then
    Exit;
  if (cbSheet.ItemIndex = FShownSheet) and (seHeader.Value = FShownHeader) then
    Exit;
  if OkToDiscard then
    LoadFile(FFile, cbSheet.ItemIndex, False)
  else
  begin
    FLoading := True;
    cbSheet.ItemIndex := FShownSheet;
    seHeader.Value := FShownHeader;
    FLoading := False;
  end;
end;

procedure TMainForm.OptionChange(Sender: TObject);
begin
  RefreshPage;
end;

procedure TMainForm.PageChange(Sender: TObject);
begin
  CommitEdits;
  RefreshPage;
end;

procedure TMainForm.NoticeClose(Sender: TObject);
begin
  pnlNotice.Visible := False;
end;

procedure TMainForm.VarSelection(Sender: TObject; ACol, ARow: Integer);
begin
  if not FLoading then
    ShowValues;
end;

{ Tür yalnızca yazı sütunlarında, ölçüm takma kodsuzlarda değişir. }
procedure TMainForm.VarEditor(Sender: TObject; ACol, ARow: Integer; var Editor: TWinControl);
var
  V: TVariable;
begin
  if (FAnalysis = nil) or (ARow < 1) or (ARow > FAnalysis.Count) then
    Exit;
  V := FAnalysis[ARow - 1];
  if (ACol = cType) and (not V.IsText or V.Pseudonym or not (V.TextCoded or V.Extract or (V.VarType = vtString)))
    or (ACol = cLevel) and V.Pseudonym then
    Editor := nil;
end;

procedure TMainForm.ApplyVar(ACol, ARow: Integer; const NewValue: string);
var
  V: TVariable;
  L: TLevel;
  Exact, Vague: Integer;
begin
  if FLoading or (FAnalysis = nil) or (ARow < 1) or (ARow > FAnalysis.Count) then
    Exit;
  V := FAnalysis[ARow - 1];
  if NewValue = CellText(V, ACol) then
    Exit;
  case ACol of
    cName: if CleanSpaces(NewValue) <> '' then
        FAnalysis.Rename(V, NewValue);
    cCaption: V.Caption := CleanSpaces(NewValue);
    cType:
      if NewValue = tyText then
        FAnalysis.SetPlainText(V)
      else if (NewValue = tyNumber) and V.IsText then
      begin
        if FAnalysis.ExtractNumbers(V, Exact, Vague) then
        begin
          FAnalysis.DropWarnings(V);
          FAnalysis.Warnings.Add(Format('%s: %d hücre sayıya çevrildi, kesin olmayan %d hücre boş kaldı.',
            [V.Name, Exact, Vague]));
        end
        else
          Say('Bu sütundaki yazılar sayıya çevrilemiyor.', mtInformation);
      end
      else if (NewValue = tyCoded) and not V.TextCoded then
        if not FAnalysis.CodeText(V, True) then
          Say('Bu sütunda çok fazla farklı cevap var; koda çevrilemez.', mtInformation);
    cLevel:
      for L := Low(TLevel) to High(TLevel) do
        if NewValue = LevelNames[L] then
          V.Level := L;
    cAction:
      begin
        if NewValue = actDrop then
          V.Included := False
        else if (NewValue = actKeep) or (NewValue = actAlias) then
        begin
          V.Included := True;
          FAnalysis.SetPseudonym(V, NewValue = actAlias);
        end;
      end;
  end;
  FLoading := True;
  ShowRow(ARow);
  FLoading := False;
  if V = Current then
    ShowValues;
  Changed;
end;

procedure TMainForm.VarValidate(Sender: TObject; ACol, ARow: Integer; const OldValue: string;
  var NewValue: string);
begin
  if FLoading or (FAnalysis = nil) or (ARow < 1) or (ARow > FAnalysis.Count) then
    Exit;
  ApplyVar(ACol, ARow, NewValue);
  NewValue := CellText(FAnalysis[ARow - 1], ACol);
end;

{ Tabloda görünenle gerçek ayar hiç ayrışmasın: hücre hangi yoldan değişmiş
  olursa olsun fark varsa uygular. Kaydetmeden önce de çağrılır. }
procedure TMainForm.CommitEdits;
var
  R, C: Integer;
begin
  if FLoading or (FAnalysis = nil) then
    Exit;
  gridVars.EditorMode := False;
  for R := 1 to FAnalysis.Count do
    for C := cName to cAction do
      if gridVars.Cells[C, R] <> CellText(FAnalysis[R - 1], C) then
        ApplyVar(C, R, gridVars.Cells[C, R]);
  CommitValues;
end;

procedure TMainForm.CommitValues;
var
  R: Integer;
begin
  if FLoading or (FShown = nil) then
    Exit;
  gridValues.EditorMode := False;
  for R := 1 to gridValues.RowCount - 1 do
  begin
    ApplyValue(1, R, gridValues.Cells[1, R]);
    ApplyValue(2, R, gridValues.Cells[2, R]);
  end;
end;

{ Seçenekli hücrede liste tek tıkla açılsın. }
procedure TMainForm.VarMouseUp(Sender: TObject; Button: TMouseButton; Shift: TShiftState;
  X, Y: Integer);
var
  C, R: Integer;
begin
  gridVars.MouseToCell(X, Y, C, R);
  if (Button <> mbLeft) or (R < 1) or (R <> gridVars.Row) or (C <> gridVars.Col)
    or not (C in [cType, cLevel, cAction]) then
    Exit;
  gridVars.EditorMode := True;
  if gridVars.EditorMode and (gridVars.Editor is TCustomComboBox) then
    TCustomComboBox(gridVars.Editor).DroppedDown := True;
end;

procedure TMainForm.PickDone(Sender: TObject);
begin
  if gridVars.Editor is TCustomComboBox then
    gridVars.Cells[gridVars.Col, gridVars.Row] := TCustomComboBox(gridVars.Editor).Text;
  CommitEdits;
end;

procedure TMainForm.VarColor(Sender: TObject; ACol, ARow: Integer; AState: TGridDrawState);
var
  V: TVariable;
begin
  if (FAnalysis = nil) or (ARow < 1) or (ARow > FAnalysis.Count) or (ACol = 0)
    or (gdSelected in AState) then
    Exit;
  V := FAnalysis[ARow - 1];
  if not V.Included then
    gridVars.Canvas.Font.Color := clGrayText
  else if (V.Personal <> '') and not V.Pseudonym and (ACol in [cAction, cPersonal]) then
  begin
    gridVars.Canvas.Brush.Color := $00CCF2FF;
    gridVars.Canvas.Font.Color := clBlack;
  end;
end;

{ Geçersiz kodda False döner, ayar değişmez. }
function TMainForm.ApplyValue(ACol, ARow: Integer; const NewValue: string): Boolean;
var
  N: Integer;
begin
  Result := True;
  if (FShown = nil) or (ARow < 1) or (ARow > Length(FShown.Labels)) then
    Exit;
  case ACol of
    1:
      begin
        Result := TryStrToInt(Trim(NewValue), N);
        if not Result or (FShown.Labels[ARow - 1].Code = N) then
          Exit;
        FShown.Labels[ARow - 1].Code := N;
      end;
    2:
      begin
        if FShown.Labels[ARow - 1].Caption = CleanSpaces(NewValue) then
          Exit;
        FShown.Labels[ARow - 1].Caption := CleanSpaces(NewValue);
      end;
  else
    Exit;
  end;
  btnCopyLabels.Enabled := btnAddCode.Enabled and FShown.HasLabels;
  Changed;
end;

procedure TMainForm.ValueValidate(Sender: TObject; ACol, ARow: Integer; const OldValue: string;
  var NewValue: string);
begin
  if FLoading or (FShown = nil) or (ARow < 1) or (ARow > Length(FShown.Labels)) then
    Exit;
  if ApplyValue(ACol, ARow, NewValue) then
  begin
    if ACol = 2 then
      NewValue := CleanSpaces(NewValue);
  end
  else
  begin
    NewValue := IntToStr(FShown.Labels[ARow - 1].Code);
    Say('Kod tam sayı olmalı.', mtInformation);
  end;
end;

procedure TMainForm.AddCodeClick(Sender: TObject);
var
  V: TVariable;
  NewCode, I: Integer;
begin
  CommitEdits;
  V := Current;
  if V = nil then
    Exit;
  NewCode := 1;
  for I := 0 to High(V.Labels) do
    if V.Labels[I].Code >= NewCode then
      NewCode := V.Labels[I].Code + 1;
  V.AddLabel(NewCode, '');
  V.Labels[High(V.Labels)].Source := '';
  ShowValues;
  gridValues.Row := gridValues.RowCount - 1;
  gridValues.Col := 2;
  gridValues.SetFocus;
  Changed;
end;

{ 1-5 gibi aynı kodları kullanan anket maddelerini tek seferde etiketler. }
procedure TMainForm.CopyLabelsClick(Sender: TObject);
var
  Src, V: TVariable;
  F: TForm;
  List: TCheckListBox;
  Btn: TButtonPanel;
  L: TLabel;
  I, K, J: Integer;
  Fits: Boolean;

  function HasCode(X: TVariable; Code: Integer): Boolean;
  var
    N: Integer;
  begin
    Result := False;
    for N := 0 to High(X.Labels) do
      Result := Result or (X.Labels[N].Code = Code);
  end;

begin
  CommitEdits;
  Src := Current;
  if Src = nil then
    Exit;
  F := TForm.CreateNew(Self);
  try
    F.Caption := 'Etiketleri uygula';
    F.SetBounds(0, 0, 420, 420);
    F.Position := poOwnerFormCenter;
    F.BorderIcons := [biSystemMenu];
    L := AddLabel(F, 'Aynı kodları kullanan sütunlar. Etiketlerin geçerli olduğu sütunları işaretle:', 0, 0);
    L.Align := alTop;
    L.WordWrap := True;
    L.BorderSpacing.Around := 8;
    Btn := TButtonPanel.Create(F);
    Btn.Parent := F;
    Btn.ShowButtons := [pbOK, pbCancel];
    Btn.OKButton.Caption := 'Uygula';
    Btn.CancelButton.Caption := 'Vazgeç';
    List := TCheckListBox.Create(F);
    List.Parent := F;
    List.Align := alClient;
    List.BorderSpacing.Around := 8;
    for I := 0 to FAnalysis.Count - 1 do
    begin
      V := FAnalysis[I];
      if (V = Src) or V.TextCoded or not V.Included or (V.OutType <> vtNumber)
        or (Length(V.Labels) = 0) then
        Continue;
      Fits := True;
      for K := 0 to High(V.Labels) do
        Fits := Fits and HasCode(Src, V.Labels[K].Code);
      if not Fits then
        Continue;
      J := List.Items.AddObject(V.Name + '  -  ' + V.Caption, V);
      { Yalnızca kodları birebir aynı ve boş olanlar baştan işaretli. }
      List.Checked[J] := (Length(V.Labels) = Length(Src.Labels)) and not V.HasLabels;
    end;
    if List.Items.Count = 0 then
    begin
      Say('Aynı kodları kullanan başka sütun yok.', mtInformation);
      Exit;
    end;
    if F.ShowModal <> mrOK then
      Exit;
    for I := 0 to List.Items.Count - 1 do
      if List.Checked[I] then
      begin
        V := TVariable(List.Items.Objects[I]);
        V.Labels := Copy(Src.Labels);
        V.Level := Src.Level;
      end;
    for I := 1 to FAnalysis.Count do
      ShowRow(I);
    Changed;
  finally
    F.Free;
  end;
end;

{ Kaydet penceresinde yalnızca .sps göründüğü için iki dosyayı da klasörde
  gösterir ya da syntax'ı doğrudan SPSS'te açar. }
procedure ShowSaved(const Msg, DataFile, SyntaxFile: string);
var
  Folder, Spss, Ok: string;
  Opened: Boolean;
begin
  Folder := 'Klasörde göster';
  Spss := 'SPSS''te aç';
  Ok := 'Tamam';
  case QuestionDlg(AppTitle, Msg, mtInformation,
    [mrYes, Folder, mrYesToAll, Spss, mrOK, Ok, 'IsDefault', 'IsCancel'], 0) of
    mrYes:
      begin
        {$ifdef windows}
        Opened := ShellExecuteW(0, nil, 'explorer.exe',
          PWideChar(UTF8Decode('/select,"' + DataFile + '"')), nil, SW_SHOWNORMAL) > 32;
        {$else}
        Opened := OpenDocument(ExtractFileDir(DataFile));
        {$endif}
        if not Opened then
          Say('Klasör açılamadı: ' + ExtractFileDir(DataFile), mtError);
      end;
    mrYesToAll:
      if not OpenDocument(SyntaxFile) then
        Say('.sps dosyası açılamadı. SPSS''i aç, File > Open > Syntax ile şu dosyayı seç:'
          + LineEnding + SyntaxFile, mtError);
  end;
end;

procedure TMainForm.SaveClick(Sender: TObject);
var
  D: TSaveDialog;
  Opt: TSyntaxOptions;
  DataFile, SyntaxFile, Base, Msg, ReportFile: string;
  Warnings: TStringList;
  I, N: Integer;
begin
  if FAnalysis = nil then
    Exit;
  CommitEdits;

  Msg := '';
  N := 0;
  for I := 0 to FAnalysis.Count - 1 do
    if (FAnalysis[I].Personal <> '') and (ActionText(FAnalysis[I]) = actKeep) then
    begin
      Inc(N);
      if N <= 10 then
        Msg := Msg + LineEnding + '  - ' + FAnalysis[I].Name + ' (' + FAnalysis[I].Personal + ')';
    end;
  if N > 0 then
  begin
    if N > 10 then
      Msg := Msg + LineEnding + '  ve ' + IntToStr(N - 10) + ' sütun daha';
    Msg := 'Şu sütunlarda kişisel veri olabilir ve kodlu dosyaya olduğu gibi yazılacak:' + Msg;
    if FOldWindows <> '' then
      Msg := Msg + LineEnding + LineEnding + FOldWindows;
    if not Ask(Msg, 'Yine de kaydet', 'Geri dön', mtWarning) then
      Exit;
  end;

  Warnings := TStringList.Create;
  D := TSaveDialog.Create(Self);
  try
    PickNames(ChangeFileExt(FFile, ''), False, DataFile, SyntaxFile);
    D.Title := 'Klasör seç: syntax ve kodlu veri (iki dosya) buraya yazılır';
    D.Filter := 'SPSS syntax|*.sps';
    D.DefaultExt := 'sps';
    D.InitialDir := ExtractFileDir(SyntaxFile);
    D.FileName := ExtractFileName(SyntaxFile);
    D.Options := D.Options + [ofOverwritePrompt, ofPathMustExist];
    if not D.Execute then
      Exit;
    SyntaxFile := D.FileName;
    Base := ChangeFileExt(SyntaxFile, '');
    DataFile := StringReplace(ExtractFileName(Base), '_syntax', '_kodlu', []);
    if DataFile = ExtractFileName(Base) then
      DataFile := DataFile + '_kodlu';
    DataFile := AppendPathDelim(ExtractFileDir(SyntaxFile)) + DataFile + '.xlsx';
    ReportFile := '';
    if chkReport.Checked then
      ReportFile := ChangeFileExt(StringReplace(DataFile, '_kodlu', '_rapor', []), '.txt');
    if FileExists(DataFile) and not Ask(ExtractFileName(DataFile)
      + ' zaten var. Üstüne yazılsın mı?', 'Üstüne yaz', 'Vazgeç', mtConfirmation) then
      Exit;
    if (ReportFile <> '') and FileExists(ReportFile) and not Ask(ExtractFileName(ReportFile)
      + ' zaten var. Üstüne yazılsın mı?', 'Üstüne yaz', 'Vazgeç', mtConfirmation) then
      Exit;
    Opt.Legacy := cbSpss.ItemIndex = 1;
    Opt.DataFile := '';
    if chkGetData.Checked then
      Opt.DataFile := DataFile;
    Screen.Cursor := crHourGlass;
    try
      ExportFiles(FAnalysis, Opt, FFile, DataFile, SyntaxFile, Warnings);
      if ReportFile <> '' then
        WriteReport(FAnalysis, FFile, ReportFile);
    finally
      Screen.Cursor := crDefault;
    end;
    FDirty := False;
    Msg := 'İki dosya kaydedildi. Klasör:' + LineEnding + '  ' + ExtractFileDir(SyntaxFile)
      + LineEnding + LineEnding + '1) ' + ExtractFileName(DataFile) + '  (kodlu veri)'
      + LineEnding + '2) ' + ExtractFileName(SyntaxFile) + '  (syntax)';
    if ReportFile <> '' then
      Msg := Msg + LineEnding + '3) ' + ExtractFileName(ReportFile) + '  (rapor)';
    if chkGetData.Checked then
      Msg := Msg + LineEnding + LineEnding + 'SPSS''te .sps dosyasını aç ve Run > All de.'
    else
      Msg := Msg + LineEnding + LineEnding + 'SPSS''te önce kodlu veri dosyasını aç, sonra .sps dosyasını çalıştır.';
    if Warnings.Count > 0 then
      Msg := Msg + LineEnding + LineEnding + Trim(Warnings.Text);
    ShowSaved(Msg, DataFile, SyntaxFile);
  finally
    D.Free;
    Warnings.Free;
  end;
end;

procedure TMainForm.CloseAsk(Sender: TObject; var CanClose: Boolean);
begin
  CommitEdits;
  CanClose := OkToDiscard;
end;

procedure TMainForm.AppError(Sender: TObject; E: Exception);
begin
  Screen.Cursor := crDefault;
  if E is EUserError then
    Say(E.Message, mtError)
  else
    Say('Beklenmeyen bir hata oldu: ' + E.ClassName + LineEnding + E.Message, mtError);
end;

end.
