{ SPSS komut dosyası (.sps) üretimi. }
unit sssyntax;

{$mode objfpc}{$H+}{$codepage utf8}

interface

uses Classes, ssanalyze;

type
  TSyntaxOptions = record
    { True: SPSS 20 (Windows-1254). False: SPSS 21 ve sonrası (UTF-8 + BOM). }
    Legacy: Boolean;
    { Boş değilse syntax'ın başına bu dosyayı açan GET DATA konur. }
    DataFile: string;
  end;

{ Dosyaya yazılmaya hazır baytlar. Kısaltma ve kayıp karakterler Warnings'e eklenir. }
function BuildSyntax(A: TAnalysis; const Opt: TSyntaxOptions; Warnings: TStrings): RawByteString;

implementation

uses SysUtils, sstext;

const
  NL = #13#10;
  MaxLine = 200;
  MaxVarLabel = 256;   { SPSS sınırı, bayt }
  MaxValueLabel = 120; { SPSS sınırı, bayt }

{ Tırnaklı SPSS metni. Uzun metin 'a' + 'b' biçiminde satırlara bölünür. }
function Quote(const S: string): string;
var
  Rest, Part: string;
begin
  Rest := S;
  Result := '';
  repeat
    Part := TruncateUtf8(Rest, MaxLine);
    { TruncateUtf8 sondaki boşluğu atar; Rest'te kalır, kaybolmaz. }
    Delete(Rest, 1, Length(Part));
    if Result <> '' then
      Result := Result + ' +' + NL + '    ';
    Result := Result + '''' + StringReplace(Part, '''', '''''', [rfReplaceAll]) + '''';
  until Rest = '';
end;

{ Adları satır uzunluğunu aşmadan yan yana dizer. }
function JoinNames(Names: TStrings): string;
var
  I, Line: Integer;
begin
  Result := '';
  Line := 0;
  for I := 0 to Names.Count - 1 do
  begin
    if (I > 0) and (Line + Length(Names[I]) > 70) then
    begin
      Result := Result + NL + '  ';
      Line := 0;
    end
    else if I > 0 then
      Result := Result + ' ';
    Result := Result + Names[I];
    Inc(Line, Length(Names[I]) + 1);
  end;
end;

function BuildSyntax(A: TAnalysis; const Opt: TSyntaxOptions; Warnings: TStrings): RawByteString;
const
  LevelNames: array[TLevel] of string = ('NOMINAL', 'ORDINAL', 'SCALE');
var
  S: string;

  procedure Line(const T: string);
  begin
    S := S + T + NL;
  end;

  { Etiketi SPSS'in bayt sınırına göre kısaltır; Türkçe harf UTF-8'de 2 bayttır. }
  function Fit(const T: string; Max: Integer; const VarName: string): string;
  var
    Lost: Integer;
    Raw: RawByteString;
    Cut: Boolean;
  begin
    if Opt.Legacy then
    begin
      Lost := 0;
      Raw := Utf8ToCp1254(T, Lost);
      if Lost > 0 then
        Warnings.Add(Format('%s: etikette Windows-1254''te olmayan %d karakter "?" oldu.', [VarName, Lost]));
      Cut := Length(Raw) > Max;
      Result := TrimRight(Cp1254ToUtf8(Copy(Raw, 1, Max)));
    end
    else
    begin
      Cut := Length(T) > Max;
      Result := TruncateUtf8(T, Max);
    end;
    if Cut then
      Warnings.Add(Format('%s: etiket SPSS sınırını (%d bayt) aştığı için kısaltıldı.', [VarName, Max]));
  end;

  function LabelBlock(V: TVariable): string;
  var
    I, K: Integer;
    Seen: Boolean;
  begin
    Result := '';
    for I := 0 to High(V.Labels) do
    begin
      { Aynı kod verilerek birleştirilen cevaplarda ilk etiket geçerli. }
      Seen := V.Labels[I].Caption = '';
      for K := 0 to I - 1 do
        if (V.Labels[K].Code = V.Labels[I].Code) and (V.Labels[K].Caption <> '') then
          Seen := True;
      if Seen then
        Continue;
      Result := Result + NL + '    ' + IntToStr(V.Labels[I].Code) + ' '
        + Quote(Fit(V.Labels[I].Caption, MaxValueLabel, V.Name));
    end;
  end;

var
  I, K, Lost: Integer;
  V: TVariable;
  L: TLevel;
  T: string;
  First: Boolean;
  Blocks: TStringList; { değer etiketi metni -> aynı etiketleri kullanan adlar }
  Names: TStringList;
begin
  S := '';
  if Opt.Legacy then
  begin
    Line('* Kodlama: Windows-1254, SPSS 20 için.');
    Line('');
  end
  else
  begin
    Line('* Encoding: UTF-8.');
    Line('');
  end;

  if Opt.DataFile <> '' then
  begin
    Line('GET DATA');
    Line('  /TYPE=XLSX');
    { Yol bölünmez: metin birleştirme (+) burada her sürümde kabul edilmeyebilir. }
    Line('  /FILE=''' + StringReplace(Opt.DataFile, '''', '''''', [rfReplaceAll]) + '''');
    Line('  /SHEET=name ''Veri''');
    Line('  /CELLRANGE=full');
    Line('  /READNAMES=on.');
    Line('EXECUTE.');
    Line('');
  end;

  First := True;
  for I := 0 to A.Count - 1 do
  begin
    V := A[I];
    if not V.Included or (V.Caption = '') then
      Continue;
    if First then
      S := S + 'VARIABLE LABELS'
    else
      S := S + NL + '  /';
    if First then
      S := S + NL + '  ';
    First := False;
    S := S + V.Name + ' ' + Quote(Fit(V.Caption, MaxVarLabel, V.Name));
  end;
  if not First then
  begin
    Line('.');
    Line('');
  end;

  Blocks := TStringList.Create;
  try
    Blocks.CaseSensitive := True;
    Blocks.UseLocale := False;
    Blocks.OwnsObjects := True;
    for I := 0 to A.Count - 1 do
    begin
      if not A[I].Included or not A[I].HasLabels then
        Continue;
      T := LabelBlock(A[I]);
      if Blocks.IndexOf(T) < 0 then
        Blocks.AddObject(T, TStringList.Create);
      TStringList(Blocks.Objects[Blocks.IndexOf(T)]).Add(A[I].Name);
    end;
    if Blocks.Count > 0 then
    begin
      S := S + 'VALUE LABELS';
      for I := 0 to Blocks.Count - 1 do
      begin
        S := S + NL + '  ';
        if I > 0 then
          S := S + '/';
        S := S + JoinNames(TStringList(Blocks.Objects[I])) + Blocks[I];
      end;
      Line('.');
      Line('');
    end;
  finally
    Blocks.Free;
  end;

  First := True;
  for I := 0 to A.Count - 1 do
    if A[I].Included and not A[I].Pseudonym and (Length(A[I].Labels) > 0) and not A[I].HasLabels then
    begin
      if First then
        Line('* Aşağıdaki değişkenlerde sayı kodları var. Koddan ibaretse anlamlarını yaz ve baştaki yıldızı sil.');
      First := False;
      T := '* VALUE LABELS ' + A[I].Name;
      for K := 0 to High(A[I].Labels) do
        T := T + ' ' + IntToStr(A[I].Labels[K].Code) + ' ''...''';
      Line(T + '.');
    end;
  if not First then
    Line('');

  Names := TStringList.Create;
  try
    First := True;
    for L := Low(TLevel) to High(TLevel) do
    begin
      Names.Clear;
      for I := 0 to A.Count - 1 do
        if A[I].Included and (A[I].OutLevel = L) then
          Names.Add(A[I].Name);
      if Names.Count = 0 then
        Continue;
      if First then
        S := S + 'VARIABLE LEVEL' + NL + '  '
      else
        S := S + NL + '  /';
      First := False;
      S := S + JoinNames(Names) + ' (' + LevelNames[L] + ')';
    end;
    Line('.');
    Line('');
  finally
    Names.Free;
  end;
  Line('EXECUTE.');

  if Opt.Legacy then
  begin
    Lost := 0;
    Result := Utf8ToCp1254(S, Lost);
  end
  else
  begin
    { U+FEFF, UTF-8 olarak EF BB BF }
    Result := UTF8Encode(UnicodeString(WideChar($FEFF))) + S;
  end;
end;

end.
