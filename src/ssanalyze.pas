{ Sayfadaki sütunlardan SPSS değişkenlerini çıkarır: ad, etiket, tür, ölçüm
  düzeyi, değer kodları. Uyarılarda veri değeri değil, satır numarası verilir. }
unit ssanalyze;

{$mode objfpc}{$H+}{$codepage utf8}

interface

uses Classes, Contnrs, sssheet;

type
  TVarType = (vtNumber, vtString, vtDate, vtTime);
  TLevel = (lvNominal, lvOrdinal, lvScale);

  TValueLabel = record
    Code: Integer;
    Caption: string;
    Source: string; { Excel'deki yazı ya da sayı }
  end;

  TVariable = class
    Col: Integer;
    Name: string;       { SPSS değişken adı }
    Caption: string;    { VARIABLE LABELS metni }
    VarType: TVarType;
    Level: TLevel;
    CommaDecimal: Boolean; { metin sayılarda ondalık ayırıcı virgül }
    ThousandSep: Char;
    ScaleIndex: Integer; { kullanılan hazır kalıp; yoksa -1 }
    Extract: Boolean;   { yazının içindeki sayı alınıyor }
    TextCoded: Boolean; { Excel'deki yazı sayı koduna çevriliyor }
    Labels: array of TValueLabel;
    Keys: TStringList;  { Labels ile aynı sırada, cevabın FoldKey'i }
    Seen: TStringList;  { Excel'deki yazım -> Labels sırası; aynı cevabı yeniden çözmemek için }
    Aliases: TStringList; { takma kod tablosu; hiçbir dosyaya yazılmaz }
    Included: Boolean;  { False: kullanıcı sütunu çıkardı }
    Pseudonym: Boolean; { değerlerin yerine K00001 gibi takma kod }
    IsText: Boolean;    { Excel'de yazı; koda çevrilebilir }
    Personal: string;   { KVKK açısından neden dikkat gerektiği; boşsa bulgu yok }
    constructor Create;
    destructor Destroy; override;
    procedure AddLabel(Code: Integer; const ACaption: string);
    { Dosyaya yazılan tür: takma kodlu sütun hep metindir. }
    function OutType: TVarType;
    function OutLevel: TLevel;
    function HasLabels: Boolean;
  end;

  TAnalysis = class
  private
    FVars: TObjectList;
    function GetVar(I: Integer): TVariable;
    function PlainValue(V: TVariable; Row: Integer): TCell;
    procedure MatchCodeColumns;
    procedure AlignScales;
    function LikelyHeaderRow: Integer;
    procedure CheckConstants;
  public
    Sheet: TSheet;
    HeaderRow: Integer;   { 0'dan başlar }
    CaseCount: Integer;
    Warnings: TStringList;
    { AHeaderRow -1 ise başlık satırını kendisi bulur. }
    constructor Create(ASheet: TSheet; AHeaderRow: Integer);
    destructor Destroy; override;
    function Count: Integer;
    function IncludedCount: Integer;
    { Yazı cevapları sayıya kodlar. Uygun değilse False döner, sütun metin kalır.
      Force: kullanıcı istedi, daha çok kategoriye izin ver. }
    function CodeText(V: TVariable; Force: Boolean; Prefer: Integer = -1): Boolean;
    procedure SetPlainText(V: TVariable);
    { Türü değişen sütunun eski uyarılarını siler. }
    procedure DropWarnings(V: TVariable);
    { "66,649 (2025)" gibi yazılardan sayıyı alır. "Above 10,000" ve "11 - 50"
      gibi kesin olmayanlar boş kalır. Çoğu hücre uymuyorsa False döner. }
    function ExtractNumbers(V: TVariable; out Exact, Vague: Integer): Boolean;
    procedure SetPseudonym(V: TVariable; On_: Boolean);
    { Hücrenin SPSS'e gidecek hali: kodlanmış, sayıya veya tarihe çevrilmiş. }
    function Value(V: TVariable; Row: Integer): TCell;
    { İstenen adı kurallara uydurur, başka sütunla çakışmasını önler. }
    procedure Rename(V: TVariable; const Wanted: string);
    property Vars[I: Integer]: TVariable read GetVar; default;
  end;

{ "Öğrenim Durumu" -> "ogrenim_durumu". Used'daki adlarla çakışmaz, Used'a ekler.
  Keep: "Katilimci_ID" gibi kurala uyan ad olduğu gibi kalır. }
function MakeVarName(const Header: string; Index: Integer; Used: TStrings; Keep: Boolean): string;
function IsValidVarName(const S: string): Boolean;

{ "12,5" / "1.250,75" / "12.5" gibi metin sayılar. CommaDecimal: sütunda ondalık
  virgül kullanılıyor, nokta binlik ayırıcı. }
function ParseNumber(const S: string; CommaDecimal: Boolean; out V: Double): Boolean;

implementation

uses SysUtils, Math, sstext, sskvkk;

const
  MaxCategories = 25;
  MaxForcedCategories = 200;
  MaxNumericCodes = 11;

type
  TScale = record
    Level: TLevel;
    First: Integer;
    Items: string; { | ile ayrılmış, küçükten büyüğe }
  end;

const
  { Sırası bilinen cevap kalıpları. Bir sütundaki bütün cevaplar bir kalıba
    uyuyorsa, verilmeyen seçenekler de kodunu korur. }
  Scales: array[0..23] of TScale = (
    (Level: lvOrdinal; First: 1; Items: 'Düşük|Orta|Yüksek'),
    (Level: lvOrdinal; First: 1; Items: 'Düşük|Orta|Yüksek|Çok yüksek'),
    (Level: lvOrdinal; First: 1; Items: 'Düşük|Orta|Yüksek|Kritik'),
    (Level: lvOrdinal; First: 1; Items: 'Az|Orta|Çok'),
    (Level: lvOrdinal; First: 1; Items: 'Küçük|Orta|Büyük'),
    (Level: lvNominal; First: 1; Items: 'Kadın|Erkek'),
    (Level: lvNominal; First: 1; Items: 'Kız|Erkek'),
    (Level: lvNominal; First: 0; Items: 'Hayır|Evet'),
    (Level: lvNominal; First: 0; Items: 'Yok|Var'),
    (Level: lvOrdinal; First: 1; Items: 'Kesinlikle katılmıyorum|Katılmıyorum|Kararsızım|Katılıyorum|Kesinlikle katılıyorum'),
    (Level: lvOrdinal; First: 1; Items: 'Kesinlikle katılmıyorum|Katılmıyorum|Ne katılıyorum ne katılmıyorum|Katılıyorum|Kesinlikle katılıyorum'),
    (Level: lvOrdinal; First: 1; Items: 'Kesinlikle katılmıyorum|Katılmıyorum|Kısmen katılıyorum|Katılıyorum|Kesinlikle katılıyorum'),
    (Level: lvOrdinal; First: 1; Items: 'Hiç katılmıyorum|Katılmıyorum|Kararsızım|Katılıyorum|Tamamen katılıyorum'),
    (Level: lvOrdinal; First: 1; Items: 'Hiç katılmıyorum|Az katılıyorum|Orta düzeyde katılıyorum|Çok katılıyorum|Tamamen katılıyorum'),
    (Level: lvOrdinal; First: 1; Items: 'Hiçbir zaman|Nadiren|Bazen|Sık sık|Her zaman'),
    (Level: lvOrdinal; First: 1; Items: 'Hiçbir zaman|Nadiren|Bazen|Genellikle|Her zaman'),
    (Level: lvOrdinal; First: 1; Items: 'Hiçbir zaman|Nadiren|Bazen|Çoğu zaman|Her zaman'),
    (Level: lvOrdinal; First: 1; Items: 'Hiç memnun değilim|Memnun değilim|Kararsızım|Memnunum|Çok memnunum'),
    (Level: lvOrdinal; First: 1; Items: 'Çok kötü|Kötü|Orta|İyi|Çok iyi'),
    (Level: lvOrdinal; First: 1; Items: 'Çok düşük|Düşük|Orta|Yüksek|Çok yüksek'),
    (Level: lvOrdinal; First: 1; Items: 'Okuryazar değil|Okuryazar|İlkokul|Ortaokul|Lise|Ön lisans|Lisans|Yüksek lisans|Doktora'),
    (Level: lvOrdinal; First: 1; Items: 'Okuryazar değil|Okuryazar|İlkokul|Ortaokul|Lise|Önlisans|Lisans|Yüksek lisans|Doktora'),
    (Level: lvOrdinal; First: 1; Items: 'İlkokul|Ortaokul|Lise|Üniversite|Yüksek lisans|Doktora'),
    (Level: lvOrdinal; First: 1; Items: 'İlköğretim|Lise|Üniversite|Lisansüstü'));

  Reserved = ' ALL AND BY EQ GE GT LE LT NE NOT OR TO WITH ';

constructor TVariable.Create;
begin
  Keys := TStringList.Create;
  Keys.CaseSensitive := True;
  Keys.UseLocale := False;
  Seen := TStringList.Create;
  Seen.CaseSensitive := True;
  Seen.UseLocale := False;
  Seen.Sorted := True;
  Aliases := TStringList.Create;
  Aliases.CaseSensitive := True;
  Aliases.UseLocale := False;
  Aliases.Sorted := True;
  Included := True;
  ScaleIndex := -1;
end;

destructor TVariable.Destroy;
begin
  Keys.Free;
  Aliases.Free;
  Seen.Free;
  inherited Destroy;
end;

procedure TVariable.AddLabel(Code: Integer; const ACaption: string);
begin
  SetLength(Labels, Length(Labels) + 1);
  Labels[High(Labels)].Code := Code;
  Labels[High(Labels)].Caption := ACaption;
  Labels[High(Labels)].Source := ACaption;
  if ACaption = '' then
    Labels[High(Labels)].Source := IntToStr(Code);
  Keys.Add(FoldKey(ACaption));
end;

function TVariable.OutType: TVarType;
begin
  Result := VarType;
  if Pseudonym then
    Result := vtString;
end;

function TVariable.OutLevel: TLevel;
begin
  Result := Level;
  if Pseudonym then
    Result := lvNominal;
end;

function TVariable.HasLabels: Boolean;
var
  I: Integer;
begin
  Result := False;
  if not Pseudonym then
    for I := 0 to High(Labels) do
      Result := Result or (Labels[I].Caption <> '');
end;

function IsValidVarName(const S: string): Boolean;
var
  I: Integer;
begin
  Result := (S <> '') and (Length(S) <= 60) and (S[1] in ['A'..'Z', 'a'..'z'])
    and (S[Length(S)] <> '_') and (Pos(' ' + UpperCase(S) + ' ', Reserved) = 0);
  for I := 1 to Length(S) do
    Result := Result and (S[I] in ['A'..'Z', 'a'..'z', '0'..'9', '_']);
end;

function MakeVarName(const Header: string; Index: Integer; Used: TStrings; Keep: Boolean): string;
var
  Src, Base, Suffix: string;
  I, P: Integer;
begin
  Src := AsciiKey(Header);
  Base := '';
  for I := 1 to Length(Src) do
    if Src[I] in ['a'..'z', '0'..'9'] then
      Base := Base + Src[I]
    else if (Base <> '') and (Base[Length(Base)] <> '_') then
      Base := Base + '_';
  { Uzun anket sorularını kelime sınırından kısalt. }
  if Length(Base) > 32 then
  begin
    P := 33;
    while (P > 12) and (Base[P] <> '_') do
      Dec(P);
    if P <= 12 then
      P := 33;
    Base := Copy(Base, 1, P - 1);
  end;
  while (Base <> '') and (Base[Length(Base)] = '_') do
    SetLength(Base, Length(Base) - 1);
  if Base = '' then
    Base := 'degisken_' + IntToStr(Index + 1)
  else if Base[1] in ['0'..'9'] then
    Base := 's' + Base;
  if Pos(' ' + UpperCase(Base) + ' ', Reserved) > 0 then
    Base := Base + '_1';
  if Keep and IsValidVarName(CleanSpaces(Header)) then
    Base := CleanSpaces(Header);
  Result := Base;
  I := 2;
  while Used.IndexOf(Result) >= 0 do
  begin
    Suffix := '_' + IntToStr(I);
    Result := Base + Suffix;
    Inc(I);
  end;
  Used.Add(Result);
end;

function Digits(const S: string): Boolean;
var
  I: Integer;
begin
  Result := S <> '';
  for I := 1 to Length(S) do
    if not (S[I] in ['0'..'9']) then
      Exit(False);
end;

function ParseNumber(const S: string; CommaDecimal: Boolean; out V: Double): Boolean;
var
  T, W, F, G: string;
  P, E, K: Integer;
  Sep: Char;
begin
  Result := False;
  V := 0;
  T := CleanSpaces(S);
  if (T <> '') and (T[1] in ['-', '+']) then
    Delete(T, 1, 1);
  if CommaDecimal then
    Sep := ','
  else
    Sep := '.';
  P := Pos(Sep, T);
  if P > 0 then
  begin
    W := Copy(T, 1, P - 1);
    F := Copy(T, P + 1, MaxInt);
    if not Digits(F) then
      Exit;
  end
  else
  begin
    W := T;
    F := '';
  end;
  if CommaDecimal and (Pos('.', W) > 0) then
  begin
    { binlik noktalar: 1.250 / 12.500.000 }
    G := '';
    K := 0;
    while W <> '' do
    begin
      P := Pos('.', W);
      if P = 0 then
        P := Length(W) + 1;
      E := P - 1;
      if ((K = 0) and ((E < 1) or (E > 3))) or ((K > 0) and (E <> 3)) then
        Exit;
      G := G + Copy(W, 1, E);
      Delete(W, 1, P);
      Inc(K);
    end;
    W := G;
  end;
  if not Digits(W) then
    Exit;
  { Baştaki sıfır ya da çok uzun sayı: numara/kimlik/telefon, miktar değil. }
  if ((Length(W) > 1) and (W[1] = '0')) or (Length(W) > 10) then
    Exit;
  if F <> '' then
    W := W + '.' + F;
  Val(W, V, E);
  if E <> 0 then
    Exit;
  if CleanSpaces(S)[1] = '-' then
    V := -V;
  Result := True;
end;

{ "1.234" ya da "1,234": ayırıcı binlik mi ondalık mı tek başına belli değil.
  "0.212", "7.6795" ve "1234.567" ise ancak ondalık olabilir. }
function Ambiguous3(const S: string; Sep: Char): Boolean;
var
  P: Integer;
  T: string;
begin
  T := S;
  if (T <> '') and (T[1] in ['-', '+']) then
    Delete(T, 1, 1);
  P := Pos(Sep, T);
  Result := (P > 1) and (P <= 4) and (T[1] <> '0') and Digits(Copy(T, 1, P - 1))
    and Digits(Copy(T, P + 1, MaxInt)) and (Length(T) - P = 3);
end;

{ 24.12.2026 veya 2026-12-24 }
function ParseDate(const S: string; out V: Double): Boolean;
var
  T: string;
  A, B, D, M, Y: Integer;
  Dt: TDateTime;
begin
  Result := False;
  V := 0;
  T := CleanSpaces(S);
  if (Length(T) = 10) and (T[5] = '-') and (T[8] = '-') then
  begin
    if not (Digits(Copy(T, 1, 4)) and Digits(Copy(T, 6, 2)) and Digits(Copy(T, 9, 2))) then
      Exit;
    Y := StrToInt(Copy(T, 1, 4));
    M := StrToInt(Copy(T, 6, 2));
    D := StrToInt(Copy(T, 9, 2));
  end
  else
  begin
    A := Pos('.', T);
    if A = 0 then
      Exit;
    B := Pos('.', T, A + 1);
    if (B = 0) or (A > 3) or (B - A > 3) or (Length(T) - B <> 4) then
      Exit;
    if not (Digits(Copy(T, 1, A - 1)) and Digits(Copy(T, A + 1, B - A - 1))
      and Digits(Copy(T, B + 1, 4))) then
      Exit;
    D := StrToInt(Copy(T, 1, A - 1));
    M := StrToInt(Copy(T, A + 1, B - A - 1));
    Y := StrToInt(Copy(T, B + 1, 4));
  end;
  Result := (Y > 1900) and TryEncodeDate(Y, M, D, Dt);
  if Result then
    V := Dt; { 1900-03-01'den sonra Excel ile aynı seri numarası }
end;

function CompareTr(List: TStringList; A, B: Integer): Integer;
begin
  Result := TrCompare(List[A], List[B]);
end;

function ScaleFits(Index: Integer; Keys: TStrings): Boolean;
var
  K: Integer;
  Items: TStringList;
begin
  Items := TStringList.Create;
  try
    Items.CaseSensitive := True;
    Items.UseLocale := False;
    Items.StrictDelimiter := True;
    Items.Delimiter := '|';
    Items.DelimitedText := Scales[Index].Items;
    for K := 0 to Items.Count - 1 do
      Items[K] := AsciiKey(Items[K]);
    K := 0;
    while (K < Keys.Count) and (Items.IndexOf(AsciiKey(Keys[K])) >= 0) do
      Inc(K);
    Result := K = Keys.Count;
  finally
    Items.Free;
  end;
end;

{ Bütün cevapları kapsayan ilk hazır kalıp; yoksa -1. Türkçe harfsiz yazım
  ("Dusuk Risk") da tanınır. Prefer: önce bu kalıp denenir. Cevapların hepsi
  aynı kelimeyle bitiyorsa ("Düşük Risk", "Çok Yüksek Risk") o kelime atılarak
  da denenir ve Tail'de döner. }
function MatchScale(Keys: TStrings; Prefer: Integer; out Tail: string): Integer;

  function Find(L: TStrings): Integer;
  var
    I: Integer;
  begin
    if (Prefer >= 0) and ScaleFits(Prefer, L) then
      Exit(Prefer);
    for I := 0 to High(Scales) do
      if ScaleFits(I, L) then
        Exit(I);
    Result := -1;
  end;

var
  Short: TStringList;
  K, P: Integer;
begin
  Tail := '';
  Result := Find(Keys);
  if (Result >= 0) or (Keys.Count < 2) then
    Exit;
  P := LastDelimiter(' ', Keys[0]);
  if P = 0 then
    Exit;
  Tail := Copy(Keys[0], P, MaxInt);
  Short := TStringList.Create;
  try
    for K := 0 to Keys.Count - 1 do
    begin
      P := Length(Keys[K]) - Length(Tail);
      if (P < 1) or (Copy(Keys[K], P + 1, MaxInt) <> Tail) then
      begin
        Tail := '';
        Exit;
      end;
      Short.Add(Copy(Keys[K], 1, P));
    end;
    Result := Find(Short);
    if Result < 0 then
      Tail := '';
  finally
    Short.Free;
  end;
end;

{ Takma kod tablosunun anahtarı: aynı kişi aynı kodu alır. }
function AliasKey(const C: TCell): string;
begin
  if C.Kind = ckText then
    Result := FoldKey(C.Text)
  else
    Result := NumToStr(C.Num);
end;

procedure TAnalysis.Rename(V: TVariable; const Wanted: string);
var
  Used: TStringList;
  I: Integer;
  OldName: string;
begin
  OldName := V.Name;
  Used := TStringList.Create;
  try
    Used.CaseSensitive := False;
    for I := 0 to Count - 1 do
      if Vars[I] <> V then
        Used.Add(Vars[I].Name);
    V.Name := MakeVarName(Wanted, V.Col, Used, True);
  finally
    Used.Free;
  end;
  for I := 0 to Warnings.Count - 1 do
    if Pos(OldName + ':', Warnings[I]) = 1 then
      Warnings[I] := V.Name + Copy(Warnings[I], Length(OldName) + 1, MaxInt);
end;

procedure TAnalysis.DropWarnings(V: TVariable);
var
  I: Integer;
begin
  for I := Warnings.Count - 1 downto 0 do
    if Pos(V.Name + ':', Warnings[I]) = 1 then
      Warnings.Delete(I);
end;

procedure TAnalysis.SetPlainText(V: TVariable);
begin
  V.VarType := vtString;
  V.Level := lvNominal;
  V.TextCoded := False;
  V.ScaleIndex := -1;
  V.Extract := False;
  V.Labels := nil;
  V.Keys.Clear;
  V.Seen.Clear;
end;

function TAnalysis.CodeText(V: TVariable; Force: Boolean; Prefer: Integer): Boolean;
var
  Keys, Shown, Raw, Items: TStringList;
  I, K, S, MaxCount, NonEmpty: Integer;
  T, Tail: string;
  TooLong, Found: Boolean;
begin
  Result := False;
  SetPlainText(V);
  MaxCount := MaxCategories;
  if Force then
    MaxCount := MaxForcedCategories;
  NonEmpty := 0;
  Keys := TStringList.Create;
  Shown := TStringList.Create;
  Raw := TStringList.Create;
  Items := TStringList.Create;
  try
    Raw.CaseSensitive := True;
    Raw.UseLocale := False;
    Raw.Sorted := True;
    Keys.CaseSensitive := True;
    Keys.UseLocale := False;
    TooLong := False;
    for I := HeaderRow + 1 to Sheet.RowCount - 1 do
    begin
      T := Value(V, I).Text;
      if T = '' then
        Continue;
      Inc(NonEmpty);
      if Length(T) > 120 then
        TooLong := True;
      if Raw.Find(T, K) then
        Continue; { bu yazım zaten değerlendirildi }
      if Raw.Count > 5000 then
        Exit;
      Raw.Add(T);
      if Keys.IndexOf(FoldKey(T)) < 0 then
      begin
        Keys.Add(FoldKey(T));
        Shown.Add(T);
      end;
      if Keys.Count > MaxCount then
        Exit;
    end;
    S := MatchScale(Keys, Prefer, Tail);
    V.ScaleIndex := S;
    if (S < 0) and not Force and (TooLong or (NonEmpty < 2 * Keys.Count)) then
      Exit;

    V.VarType := vtNumber;
    V.TextCoded := True;
    if S >= 0 then
    begin
      V.Level := Scales[S].Level;
      Items.StrictDelimiter := True;
      Items.Delimiter := '|';
      Items.DelimitedText := Scales[S].Items;
      for I := 0 to Items.Count - 1 do
      begin
        Items[I] := Items[I] + Tail;
        { Dosyadaki yazım korunur; "Kadin" ve "Kadın" aynı kodu alır. }
        Found := False;
        for K := 0 to Shown.Count - 1 do
          if AsciiKey(Shown[K]) = AsciiKey(Items[I]) then
          begin
            V.AddLabel(Scales[S].First + I, Shown[K]);
            Found := True;
          end;
        if not Found then
          V.AddLabel(Scales[S].First + I, Items[I]);
      end;
    end
    else
    begin
      Shown.CustomSort(@CompareTr);
      for I := 0 to Shown.Count - 1 do
        V.AddLabel(I + 1, Shown[I]);
    end;
    Result := True;
    if Force then
      Exit; { uyarılar ilk çözümlemede verildi }
    if (S < 0) and (Shown.Count > 2) then
      Warnings.Add(V.Name + ': cevaplar alfabetik sırayla kodlandı. Cevapların doğal bir '
        + 'sırası varsa (az/orta/çok gibi) kodları ve ölçüm düzeyini düzelt.');
    if Raw.Count > Keys.Count then
      Warnings.Add(V.Name + ': yalnızca büyük/küçük harfi farklı yazılmış cevaplar aynı sayıldı.');
    for I := 0 to Shown.Count - 1 do
      for K := I + 1 to Shown.Count - 1 do
        if (S < 0) and (AsciiKey(Shown[I]) = AsciiKey(Shown[K])) then
          Warnings.Add(V.Name + ': "' + Shown[I] + '" ve "' + Shown[K]
            + '" ayrı kodlandı ama aynı cevap olabilir. Aynıysa ikisine aynı kodu ver.');
  finally
    Keys.Free;
    Shown.Free;
    Raw.Free;
    Items.Free;
  end;
end;

procedure TAnalysis.SetPseudonym(V: TVariable; On_: Boolean);
var
  I: Integer;
  C: TCell;
begin
  V.Aliases.Clear;
  V.Pseudonym := False;
  if not On_ then
    Exit;
  for I := HeaderRow + 1 to Sheet.RowCount - 1 do
  begin
    C := Value(V, I);
    if (C.Kind <> ckEmpty) and (V.Aliases.IndexOf(AliasKey(C)) < 0) then
      V.Aliases.AddObject(AliasKey(C), TObject(PtrInt(V.Aliases.Count + 1)));
  end;
  V.Pseudonym := True;
end;

{ Aynı ölçeğin maddeleri aynı kodları almalı: bir maddede yalnızca
  Düşük/Orta/Yüksek, ötekinde Çok düşük..Çok yüksek geçiyorsa ikisi de geniş
  kalıpla kodlanır. }
procedure TAnalysis.AlignScales;
var
  I, J, OldScale: Integer;
  V, U: TVariable;
begin
  for I := 0 to Count - 1 do
    for J := 0 to Count - 1 do
    begin
      V := Vars[I];
      U := Vars[J];
      if (V.ScaleIndex < 0) or (U.ScaleIndex < 0) or (V.ScaleIndex = U.ScaleIndex)
        or (Length(V.Labels) >= Length(U.Labels)) then
        Continue;
      { Kendi cevapları U'nun kalıbına sığmıyorsa eski kalıp yeniden seçilir. }
      OldScale := V.ScaleIndex;
      CodeText(V, True, U.ScaleIndex);
      if V.ScaleIndex <> U.ScaleIndex then
        CodeText(V, True, OldScale);
    end;
end;

{ "Risk_Kategorisi" yanında "Risk_Kategori_Kod" gibi, her yazıya tek bir sayı
  karşılık gelen bir kod sütunu varsa kendi numaramızı uydurmak yerine o kodlar
  kullanılır; kod sütununun etiketleri de yazılardan doldurulur. }
procedure TAnalysis.MatchCodeColumns;

  { "Makro_Sektor" ile "Sektor_Kod" ilgili, "Şehir" ile "Risk_Kod" değil. Küçük
    tablolarda alakasız sütunlar rastlantıyla bire bir denk düşebilir. }
  function ShareWord(const A, B: string): Boolean;
  var
    X, Y, W: string;
    P: Integer;

    function Words(const S: string): string;
    var
      Q: Integer;
    begin
      Result := AsciiKey(S);
      for Q := 1 to Length(Result) do
        if not (Result[Q] in ['a'..'z', '0'..'9']) then
          Result[Q] := ' ';
      Result := ' ' + CleanSpaces(Result) + ' ';
    end;

  begin
    X := Words(A);
    Y := TrimLeft(Words(B));
    while Y <> '' do
    begin
      P := Pos(' ', Y);
      W := Copy(Y, 1, P - 1);
      Delete(Y, 1, P);
      if (Length(W) > 1) and (Pos('kod', W) <> 1) and (Pos('code', W) <> 1)
        and (Pos(' ' + W + ' ', X) > 0) then
        Exit(True);
    end;
    Result := False;
  end;

var
  I, J, K, R: Integer;
  T, N: TVariable;
  Map: array of Integer;
  Used: array of Boolean;
  A, B: TCell;
  Name, Suffix: string;
  Swap: TValueLabel;
  Fits: Boolean;
begin
  for I := 0 to Count - 1 do
  begin
    T := Vars[I];
    if not T.TextCoded then
      Continue;
    for J := 0 to Count - 1 do
    begin
      N := Vars[J];
      Name := AsciiKey(N.Caption);
      Fits := (N.VarType = vtNumber) and not N.TextCoded and (Length(N.Labels) > 0)
        and ((Pos('kod', Name) > 0) or (Pos('code', Name) > 0))
        and (Length(T.Labels) > 1) and ShareWord(T.Caption, N.Caption);
      if not Fits then
        Continue;
      SetLength(Map, Length(T.Labels));
      SetLength(Used, Length(T.Labels));
      for K := 0 to High(Map) do
      begin
        Map[K] := 0;
        Used[K] := False;
      end;
      for R := HeaderRow + 1 to Sheet.RowCount - 1 do
      begin
        A := Sheet.Cell(R, T.Col);
        B := Value(N, R);
        if (A.Kind = ckEmpty) and (B.Kind = ckEmpty) then
          Continue;
        Fits := (A.Kind = ckText) and (B.Kind = ckNumber);
        if not Fits then
          Break;
        K := T.Keys.IndexOf(FoldKey(A.Text));
        Fits := not Used[K] or (Map[K] = Round(B.Num));
        if not Fits then
          Break;
        Used[K] := True;
        Map[K] := Round(B.Num);
      end;
      { Bire bir olmalı: iki yazı aynı koda düşmemeli. }
      for K := 0 to High(Map) do
      begin
        if Used[K] then
          for R := 0 to K - 1 do
            Fits := Fits and not (Used[R] and (Map[R] = Map[K]));
      end;
      if not Fits then
        Continue;
      { Verilmeyen seçeneklerin kod sütununda karşılığı yok; çıkarılır. }
      for K := High(Map) downto 0 do
        if Used[K] then
          T.Labels[K].Code := Map[K]
        else
        begin
          Delete(T.Labels, K, 1);
          Delete(Map, K, 1);
          T.Keys.Delete(K);
          T.Seen.Clear;
        end;
      { Kod sırasına diz; Keys ile aynı sırada kalmalı. }
      for K := 1 to High(T.Labels) do
        for R := K downto 1 do
          if T.Labels[R].Code < T.Labels[R - 1].Code then
          begin
            Swap := T.Labels[R];
            T.Labels[R] := T.Labels[R - 1];
            T.Labels[R - 1] := Swap;
            T.Keys.Exchange(R, R - 1);
          end;
      T.Seen.Clear;
      { Yazılar sırasız kategoriyse (sektör gibi) kodları da öyledir. }
      N.Level := T.Level;
      if not N.HasLabels then
        for K := 0 to High(N.Labels) do
          for R := 0 to High(T.Labels) do
            if T.Labels[R].Code = N.Labels[K].Code then
              N.Labels[K].Caption := T.Labels[R].Caption;
      { Alfabetik sıra uyarısı artık geçerli değil. }
      Suffix := T.Name + ': cevaplar alfabetik';
      for R := Warnings.Count - 1 downto 0 do
        if Pos(Suffix, Warnings[R]) = 1 then
          Warnings.Delete(R);
      Warnings.Add(T.Name + ': kodlar ' + N.Name + ' sütunundan alındı.');
      Break;
    end;
  end;
end;

{ Üstte rapor başlığı, telif notu gibi satırlar varsa asıl başlık satırını
  bulur; yoksa -1. }
function TAnalysis.LikelyHeaderRow: Integer;

  function TextCells(R: Integer): Integer;
  var
    C: Integer;
  begin
    Result := 0;
    for C := 0 to Sheet.ColCount - 1 do
      if Sheet.Cell(R, C).Kind = ckText then
        Inc(Result);
  end;

var
  R: Integer;
begin
  Result := -1;
  if (Sheet.ColCount < 3) or (TextCells(HeaderRow) > 1) then
    Exit;
  for R := HeaderRow + 1 to HeaderRow + 30 do
    if TextCells(R) * 2 > Sheet.ColCount then
      Exit(R);
end;

procedure TAnalysis.CheckConstants;
var
  I, R, N: Integer;
  C: TCell;
  First, T, List: string;
  Same: Boolean;
begin
  List := '';
  for I := 0 to Count - 1 do
  begin
    N := 0;
    Same := True;
    First := '';
    for R := HeaderRow + 1 to Sheet.RowCount - 1 do
    begin
      C := Sheet.Cell(R, Vars[I].Col);
      if C.Kind in [ckEmpty, ckError] then
        Continue;
      T := AliasKey(C);
      if N = 0 then
        First := T;
      Inc(N);
      Same := T = First;
      if not Same then
        Break;
    end;
    if Same and (N > 2) then
      List := List + ', ' + Vars[I].Name;
  end;
  if List <> '' then
    Warnings.Add('Bütün satırlarda aynı değer olan sütunlar: ' + Copy(List, 3, MaxInt)
      + '. Grup karşılaştırmasında kullanılamaz.');
end;

{ "66,649 (2025)" -> 66649. Sondaki parantezli yıl atılır. HasNote: yıl vardı. }
function NumberWithNote(const S: string; Thousands: Char; out V: Double; out HasNote: Boolean): Boolean;
var
  T: string;
  P: Integer;
begin
  T := CleanSpaces(S);
  P := Length(T) - 5;
  HasNote := (P > 1) and (T[P] = '(') and (T[Length(T)] = ')') and Digits(Copy(T, P + 1, 4));
  if HasNote then
    T := TrimRight(Copy(T, 1, P - 1));
  if Thousands = ',' then
    T := StringReplace(StringReplace(StringReplace(T, '.', '#', [rfReplaceAll]), ',', '.', [rfReplaceAll]),
      '#', ',', [rfReplaceAll]);
  { Buradan sonra nokta binlik, virgül ondalıktır. }
  Result := ParseNumber(T, True, V);
end;

function TAnalysis.ExtractNumbers(V: TVariable; out Exact, Vague: Integer): Boolean;
var
  Pass, R, Notes, N: Integer;
  C: TCell;
  D: Double;
  Note: Boolean;
  Seps: string;
  Best: Integer;
begin
  { Ayırıcı bilinmiyor; hangisi daha çok hücreyi açıklıyorsa o binliktir. }
  SetPlainText(V);
  Seps := ',.';
  Best := -1;
  Exact := 0;
  Vague := 0;
  Notes := 0;
  V.ThousandSep := ',';
  for Pass := 1 to 2 do
  begin
    N := 0;
    for R := HeaderRow + 1 to Sheet.RowCount - 1 do
    begin
      C := Sheet.Cell(R, V.Col);
      if (C.Kind = ckText) and NumberWithNote(C.Text, Seps[Pass], D, Note) then
        Inc(N);
    end;
    if N > Best then
    begin
      Best := N;
      V.ThousandSep := Seps[Pass];
    end;
  end;
  for R := HeaderRow + 1 to Sheet.RowCount - 1 do
  begin
    C := Sheet.Cell(R, V.Col);
    if C.Kind <> ckText then
      Continue;
    if NumberWithNote(C.Text, V.ThousandSep, D, Note) then
    begin
      Inc(Exact);
      if Note then
        Inc(Notes);
    end
    else
      Inc(Vague);
  end;
  Result := (Notes > 0) and (Exact >= 2 * Vague);
  if Result then
  begin
    V.VarType := vtNumber;
    V.Level := lvScale;
    V.Extract := True;
  end;
end;

constructor TAnalysis.Create(ASheet: TSheet; AHeaderRow: Integer);
var
  Used: TStringList;
  R, C: Integer;
  DotProof, CommaProof: Boolean; { dosyada kesin ondalık nokta / virgül görüldü }
  KeepNames: Boolean; { bütün başlıklar zaten SPSS adıysa dokunma }

  procedure Warn(const S: string);
  begin
    Warnings.Add(S);
  end;

  procedure SetNumericType(V: TVariable; NonEmpty: Integer);
  var
    Codes: array of Integer;
    I, K, N: Integer;
    Cell: TCell;
  begin
    V.VarType := vtNumber;
    V.Level := lvScale;
    Codes := nil;
    for I := HeaderRow + 1 to Sheet.RowCount - 1 do
    begin
      Cell := Value(V, I);
      if Cell.Kind = ckEmpty then
        Continue;
      if (Cell.Num < 0) or (Cell.Num > 99) or (Frac(Cell.Num) <> 0) then
        Exit;
      N := Trunc(Cell.Num);
      K := 0;
      while (K < Length(Codes)) and (Codes[K] < N) do
        Inc(K);
      if (K < Length(Codes)) and (Codes[K] = N) then
        Continue;
      if Length(Codes) >= MaxNumericCodes then
        Exit;
      Insert(N, Codes, K);
    end;
    if NonEmpty < 2 * Length(Codes) then
      Exit;
    if Length(Codes) <= 2 then
      V.Level := lvNominal
    else
      V.Level := lvOrdinal;
    for I := 0 to High(Codes) do
      V.AddLabel(Codes[I], ''); { anlamını kullanıcı yazacak }
  end;

  procedure AddColumn(Col: Integer);
  var
    V: TVariable;
    Header: TCell;
    Cell: TCell;
    Counts: array[TCellKind] of Integer;
    K: TCellKind;
    Exact, Vague: Integer;
    I, NonEmpty, FirstText, FirstNum, FirstErr, Hours: Integer;
    AllDate, AllNum, Comma, Doubtful, Proven: Boolean;
    T, HeaderText: string;
    D: Double;
  begin
    FillChar(Counts, SizeOf(Counts), 0);
    FirstText := -1;
    FirstNum := -1;
    FirstErr := -1;
    Hours := 0;
    Comma := False;
    for I := HeaderRow + 1 to Sheet.RowCount - 1 do
    begin
      Cell := Sheet.Cell(I, Col);
      Inc(Counts[Cell.Kind]);
      case Cell.Kind of
        ckText:
          begin
            if FirstText < 0 then
              FirstText := I;
            if Pos(',', Cell.Text) > 0 then
              Comma := True;
          end;
        ckNumber, ckDate, ckBool:
          begin
            if FirstNum < 0 then
              FirstNum := I;
            if (Cell.Kind = ckDate) and (Cell.Num < 1) then
              Inc(Hours);
          end;
        ckError:
          if FirstErr < 0 then
            FirstErr := I;
      end;
    end;
    NonEmpty := 0;
    for K in [ckNumber, ckText, ckDate, ckBool] do
      Inc(NonEmpty, Counts[K]);
    Header := Sheet.Cell(HeaderRow, Col);
    HeaderText := '';
    case Header.Kind of
      ckText: HeaderText := CleanSpaces(Header.Text);
      ckNumber: HeaderText := NumToStr(Header.Num);
      ckDate: HeaderText := FormatDateTime('dd"."mm"."yyyy', Header.Num);
    end;
    if NonEmpty = 0 then
    begin
      if HeaderText <> '' then
        Warn('"' + HeaderText + '" sütunu tamamen boş, alınmadı.');
      Exit;
    end;

    V := TVariable.Create;
    FVars.Add(V);
    V.Col := Col;
    V.Name := MakeVarName(HeaderText, Col, Used, KeepNames);
    V.Caption := HeaderText;
    V.Personal := PersonalReason(Sheet, HeaderRow, Col, HeaderText);
    if HeaderText = '' then
      Warn(V.Name + ': ' + IntToStr(Col + 1) + '. sütunun başlığı yok.');
    if FirstErr >= 0 then
      Warn(Format('%s: %d hücrede Excel hatası var (#YOK, #SAYI/0! gibi); boş sayıldı. İlki satır %d.',
        [V.Name, Counts[ckError], FirstErr + 1]));

    if Counts[ckText] = 0 then
    begin
      if Counts[ckDate] = NonEmpty then
      begin
        V.VarType := vtDate;
        if Hours = NonEmpty then
          V.VarType := vtTime;
        V.Level := lvScale;
      end
      else if Counts[ckBool] = NonEmpty then
      begin
        V.Level := lvNominal;
        V.AddLabel(0, 'Yanlış');
        V.AddLabel(1, 'Doğru');
      end
      else
      begin
        if Counts[ckDate] > 0 then
          Warn(Format('%s: sütunda hem sayı hem tarih var; tarihler Excel gün numarası olarak kaldı.',
            [V.Name]));
        SetNumericType(V, NonEmpty);
      end;
      Exit;
    end;

    V.IsText := FirstNum < 0;
    { Metin olarak saklanmış sayı veya tarih mi? }
    AllDate := True;
    AllNum := True;
    Doubtful := False;
    Proven := False;
    for I := HeaderRow + 1 to Sheet.RowCount - 1 do
    begin
      Cell := Sheet.Cell(I, Col);
      case Cell.Kind of
        ckText:
          begin
            T := CleanSpaces(Cell.Text);
            AllDate := AllDate and ParseDate(T, D);
            AllNum := AllNum and ParseNumber(T, Comma, D);
            if Comma and Ambiguous3(T, ',') or not Comma and Ambiguous3(T, '.') then
              Doubtful := True
            else if Comma and (Pos(',', T) > 0) or not Comma and (Pos('.', T) > 0) then
              Proven := True;
          end;
        ckNumber, ckBool: AllDate := False;
        ckDate: AllNum := False;
      end;
      if not (AllDate or AllNum) then
        Break;
    end;
    if AllDate then
    begin
      V.VarType := vtDate;
      V.Level := lvScale;
    end
    { Sütunun kendisi kanıtlamıyorsa dosyanın geri kalanına bakılır. }
    else if AllNum and Doubtful and not Proven
      and ((not Comma and (CommaProof or not DotProof)) or (Comma and DotProof and not CommaProof)) then
    begin
      V.VarType := vtString;
      V.Level := lvNominal;
      Warn(V.Name + ': "1.234" biçiminde yazılar var; ayırıcı binlik mi ondalık mı belli değil. '
        + 'Metin bırakıldı. Excel''de sayıya çevirip yeniden dene.');
    end
    else if AllNum then
    begin
      V.CommaDecimal := Comma;
      SetNumericType(V, NonEmpty);
      if Doubtful and not Proven then
        Warn(V.Name + ': "1.234" biçimindeki sayılarda ayırıcı ondalık sayıldı; dosyanın kalanında öyle.');
      if Copy(Sheet.SheetName, 1, 3) <> 'CSV' then
        Warn(V.Name + ': Excel''de metin olarak saklanan sayılar sayıya çevrildi.');
    end
    else if FirstNum >= 0 then
    begin
      V.VarType := vtString;
      V.Level := lvNominal;
      Warn(Format('%s: sütunda hem sayı hem yazı var, metin olarak alındı. '
        + 'Sayı olmalıysa yazı olan %d hücreyi düzelt (ilki satır %d).',
        [V.Name, Counts[ckText], FirstText + 1]));
    end
    else if IsDirectIdentifier(V.Personal) then
      SetPlainText(V)
    else if ExtractNumbers(V, Exact, Vague) then
    begin
      { Kesin olmayanlar boş kalacağı için karar kullanıcının. }
      SetPlainText(V);
      Warn(Format('%s: "1,234 (2025)" gibi sayı + yıl yazıları var, metin bırakıldı. Türünü "Sayı" '
        + 'yaparsan %d hücre sayıya çevrilir; aralık ya da "üstü/altı" diye verilen %d hücre boş kalır.',
        [V.Name, Exact, Vague]));
    end
    else
      CodeText(V, False);
  end;

  procedure FindDecimalProof;
  var
    R, C: Integer;
    Cell: TCell;
    T: string;
    D: Double;
  begin
    DotProof := False;
    CommaProof := False;
    for R := HeaderRow + 1 to Sheet.RowCount - 1 do
      for C := 0 to Sheet.RowLength(R) - 1 do
      begin
        Cell := Sheet.Cell(R, C);
        if (Cell.Kind <> ckText) or not (Cell.Text[1] in ['0'..'9', '-', '+', ' ']) then
          Continue;
        T := CleanSpaces(Cell.Text);
        if Pos(',', T) > 0 then
          CommaProof := CommaProof or (ParseNumber(T, True, D) and not Ambiguous3(T, ','))
        else if Pos('.', T) > 0 then
          DotProof := DotProof or (ParseNumber(T, False, D) and not Ambiguous3(T, '.'));
        if DotProof and CommaProof then
          Exit;
      end;
  end;

begin
  Sheet := ASheet;
  HeaderRow := AHeaderRow;
  if AHeaderRow < 0 then
  begin
    HeaderRow := 0;
    HeaderRow := Max(0, LikelyHeaderRow);
  end;
  FVars := TObjectList.Create(True);
  Warnings := TStringList.Create;
  if HeaderRow >= Sheet.RowCount then
    raise EUserError.CreateFmt('Sayfada %d. satır yok ya da sayfa boş.', [HeaderRow + 1]);
  Used := TStringList.Create;
  try
    Used.CaseSensitive := False;
    for R := HeaderRow + 1 to Sheet.RowCount - 1 do
      if not Sheet.RowIsEmpty(R) then
        Inc(CaseCount);
    if CaseCount = 0 then
      raise EUserError.Create('Başlık satırının altında veri yok.');
    FindDecimalProof;
    KeepNames := True;
    for C := 0 to Sheet.ColCount - 1 do
      if Sheet.Cell(HeaderRow, C).Kind <> ckEmpty then
        KeepNames := KeepNames and IsValidVarName(CleanSpaces(Sheet.Cell(HeaderRow, C).Text));
    for C := 0 to Sheet.ColCount - 1 do
      if Sheet.ColUsed(C) then
        AddColumn(C);
    AlignScales;
    MatchCodeColumns;
    CheckConstants;
    if AHeaderRow >= 0 then
      R := LikelyHeaderRow
    else
      R := -1;
    if R >= 0 then
      Warnings.Insert(0, Format('Sütun başlıkları %d. satırda olabilir. Başlık satırını değiştirip dene.', [R + 1]))
    else if (AHeaderRow < 0) and (HeaderRow > 0) then
      Warnings.Insert(0, Format('Başlık satırı olarak %d. satır seçildi; üstündeki satırlar alınmadı.', [HeaderRow + 1]));
    if FVars.Count = 0 then
      raise EUserError.Create('Sayfada veri içeren sütun bulunamadı.');
  finally
    Used.Free;
  end;
end;

destructor TAnalysis.Destroy;
begin
  FVars.Free;
  Warnings.Free;
  inherited Destroy;
end;

function TAnalysis.GetVar(I: Integer): TVariable;
begin
  Result := TVariable(FVars[I]);
end;

function TAnalysis.Count: Integer;
begin
  Result := FVars.Count;
end;

function TAnalysis.IncludedCount: Integer;
var
  I: Integer;
begin
  Result := 0;
  for I := 0 to Count - 1 do
    if Vars[I].Included then
      Inc(Result);
end;

function TAnalysis.Value(V: TVariable; Row: Integer): TCell;
begin
  Result := PlainValue(V, Row);
  if V.Pseudonym and (Result.Kind <> ckEmpty) then
  begin
    Result.Text := Format('K%.5d', [PtrInt(V.Aliases.Objects[V.Aliases.IndexOf(AliasKey(Result))])]);
    Result.Kind := ckText;
  end;
end;

function TAnalysis.PlainValue(V: TVariable; Row: Integer): TCell;
var
  I: Integer;
  T: string;
  D: Double;
  Note: Boolean;
begin
  Result := Sheet.Cell(Row, V.Col);
  if Result.Kind = ckError then
    Result.Kind := ckEmpty;
  if Result.Kind = ckEmpty then
    Exit;
  if V.Extract then
  begin
    if (Result.Kind = ckText) and NumberWithNote(Result.Text, V.ThousandSep, D, Note) then
    begin
      Result.Kind := ckNumber;
      Result.Num := D;
    end
    else if Result.Kind <> ckNumber then
      Result.Kind := ckEmpty;
    Exit;
  end;
  T := '';
  if Result.Kind = ckText then
    T := CleanSpaces(Result.Text);
  case V.VarType of
    vtString:
      begin
        case Result.Kind of
          ckText: ;
          ckDate: T := FormatDateTime('dd"."mm"."yyyy', Result.Num);
        else
          T := NumToStr(Result.Num);
        end;
        Result.Kind := ckText;
        Result.Text := T;
      end;
    vtDate, vtTime:
      if Result.Kind = ckText then
      begin
        ParseDate(T, D);
        Result.Kind := ckDate;
        Result.Num := D;
      end;
    vtNumber:
      if V.TextCoded then
      begin
        if V.Seen.Find(T, I) then
          I := PtrInt(V.Seen.Objects[I])
        else
        begin
          I := V.Keys.IndexOf(FoldKey(T));
          if I < 0 then
            raise Exception.Create('Kodlanmamış değer: ' + V.Name);
          V.Seen.AddObject(T, TObject(PtrInt(I)));
        end;
        Result.Kind := ckNumber;
        Result.Num := V.Labels[I].Code;
      end
      else
      begin
        if Result.Kind = ckText then
          ParseNumber(T, V.CommaDecimal, D);
        if Result.Kind = ckText then
          Result.Num := D;
        Result.Kind := ckNumber;
      end;
  end;
end;

end.
