{ Aynı dosyada kod kitabı sayfası varsa (Değişken Adı / Ölçek / Etiket /
  Değer Kodları) değişken etiketlerini, değer etiketlerini ve ölçüm düzeyini
  oradan alır. }
unit sscodebook;

{$mode objfpc}{$H+}{$codepage utf8}

interface

uses Classes, ssanalyze;

{ Bilgi ve uyarıları A.Warnings'in başına ekler. Kod kitabı yoksa False döner. }
function ApplyCodebook(A: TAnalysis; const FileName: string; Names: TStrings): Boolean;

type
  TCodePair = record
    Code: Integer;
    Caption: string;
  end;
  TCodePairs = array of TCodePair;

{ "1 = Kadın (n=72); 2 = Erkek" -> (1, Kadın), (2, Erkek). "1 – 144" -> boş. }
function ParseCodes(const S: string): TCodePairs;

{ Kod kitabı ayrı bir Excel dosyasındaysa (CSV verisinde hep öyledir). }
procedure ApplyCodebookFile(A: TAnalysis; const FileName: string);

implementation

uses SysUtils, sstext, sssheet, ssload;

{ Harf ve rakam dışındakileri atar: "Calisma_Sekli" = "Çalışma Şekli". }
function Squash(const S: string): string;
var
  K: string;
  I: Integer;
begin
  K := AsciiKey(S);
  Result := '';
  for I := 1 to Length(K) do
    if K[I] in ['a'..'z', '0'..'9'] then
      Result := Result + K[I];
end;

function LooksLikeCodebook(const SheetName: string): Boolean;
const
  Marks: array[0..6] of string = ('kodkitab', 'codebook', 'degisken', 'variable', 'sozlu', 'etiket', 'kodlama');
var
  M: string;
begin
  Result := False;
  for M in Marks do
    Result := Result or (Pos(M, Squash(SheetName)) > 0);
end;

{ I konumunda "12 =" ya da "12:" başlıyor mu? Başlıyorsa kodu ve metnin yerini verir. }
function CodeAt(const S: string; I: Integer; out Code, TextStart: Integer): Boolean;
var
  P: Integer;
begin
  P := I;
  if (P <= Length(S)) and (S[P] = '-') then
    Inc(P);
  while (P <= Length(S)) and (S[P] in ['0'..'9']) do
    Inc(P);
  Result := TryStrToInt(Copy(S, I, P - I), Code);
  while (P <= Length(S)) and (S[P] = ' ') do
    Inc(P);
  Result := Result and (P <= Length(S)) and (S[P] in ['=', ':']);
  TextStart := P + 1;
end;

{ Sondaki "(n=72)" sayımını atar. }
function StripCount(const S: string): string;
var
  P: Integer;
begin
  Result := CleanSpaces(S);
  P := Length(Result);
  while (P > 0) and (Result[P] <> '(') do
    Dec(P);
  if (P > 1) and (Result[Length(Result)] = ')')
    and (Pos('n=', StringReplace(LowerCase(Copy(Result, P + 1, 4)), ' ', '', [rfReplaceAll])) = 1) then
    Result := TrimRight(Copy(Result, 1, P - 1));
end;

function ParseCodes(const S: string): TCodePairs;
var
  I, Code, Start, NextCode, NextStart: Integer;
begin
  Result := nil;
  I := 1;
  while (I <= Length(S)) and (S[I] in [' ', #10, #13]) do
    Inc(I);
  if not CodeAt(S, I, Code, Start) then
    Exit;
  repeat
    { Metin, ardından yeni bir "kod =" gelen ayırıcıya kadar sürer; böylece
      etiketin içindeki virgül metni bölmez. }
    I := Start;
    NextStart := 0;
    while I <= Length(S) do
    begin
      if S[I] in [';', ',', '/', '|', #10, #13] then
      begin
        NextCode := I + 1;
        while (NextCode <= Length(S)) and (S[NextCode] in [' ', #10, #13]) do
          Inc(NextCode);
        if CodeAt(S, NextCode, NextCode, NextStart) then
          Break;
        NextStart := 0;
      end;
      Inc(I);
    end;
    SetLength(Result, Length(Result) + 1);
    Result[High(Result)].Code := Code;
    Result[High(Result)].Caption := StripCount(Copy(S, Start, I - Start));
    Code := NextCode;
    Start := NextStart;
  until NextStart = 0;
end;

function ParseLevel(const S: string; out L: TLevel): Boolean;
var
  K: string;
begin
  K := Squash(S);
  Result := True;
  if (Pos('nominal', K) = 1) or (Pos('sinifla', K) = 1) or (Pos('isimsel', K) = 1) then
    L := lvNominal
  else if (Pos('ordinal', K) = 1) or (Pos('sirala', K) = 1) or (Pos('sirali', K) = 1) then
    L := lvOrdinal
  else if (Pos('scale', K) = 1) or (Pos('surekli', K) = 1) or (Pos('oran', K) = 1)
    or (Pos('aralik', K) = 1) or (Pos('esitaralik', K) = 1) or (K = 'olcek') then
    L := lvScale
  else
    Result := False;
end;

function CellStr(Sheet: TSheet; R, C: Integer): string;
var
  Cell: TCell;
begin
  Result := '';
  if C < 0 then
    Exit;
  Cell := Sheet.Cell(R, C);
  case Cell.Kind of
    ckText: Result := Cell.Text;
    ckNumber: Result := NumToStr(Cell.Num);
  end;
end;

procedure SetValueLabels(A: TAnalysis; V: TVariable; const Pairs: TCodePairs; Notes: TStrings);
var
  I, K, R, Missing: Integer;
  Hit: Boolean;
  C: TCell;
begin
  if V.VarType <> vtNumber then
    Exit;
  if V.TextCoded then
  begin
    { Excel'de yazı var: kod kitabındaki kod numaraları kullanılır, ama ancak
      bütün cevaplar karşılığını buluyorsa. }
    for I := 0 to High(V.Labels) do
    begin
      Hit := False;
      for K := 0 to High(Pairs) do
        Hit := Hit or (FoldKey(Pairs[K].Caption) = V.Keys[I]);
      if not Hit then
      begin
        Notes.Add(V.Name + ': kod kitabındaki cevaplar sütundakilerle tam eşleşmiyor, kodlar uygulanmadı.');
        Exit;
      end;
    end;
    for I := 0 to High(V.Labels) do
      for K := 0 to High(Pairs) do
        if FoldKey(Pairs[K].Caption) = V.Keys[I] then
          V.Labels[I].Code := Pairs[K].Code;
    Exit;
  end;
  V.Labels := nil;
  V.Keys.Clear;
  for K := 0 to High(Pairs) do
  begin
    V.AddLabel(Pairs[K].Code, Pairs[K].Caption);
    V.Labels[High(V.Labels)].Source := IntToStr(Pairs[K].Code);
  end;
  Missing := 0;
  for R := A.HeaderRow + 1 to A.Sheet.RowCount - 1 do
  begin
    C := A.Value(V, R);
    if C.Kind = ckEmpty then
      Continue;
    Hit := False;
    for K := 0 to High(Pairs) do
      Hit := Hit or (Pairs[K].Code = C.Num);
    if not Hit then
      Inc(Missing);
  end;
  if Missing > 0 then
    Notes.Add(Format('%s: %d hücrede kod kitabında olmayan bir kod var.', [V.Name, Missing]));
end;

function ApplySheet(A: TAnalysis; Book: TSheet; Notes: TStrings): Integer;
var
  R, C, Head, NameCol, TypeCol, LevelCol, CaptionCol, CodeCol, I: Integer;
  K, T: string;
  V: TVariable;
  L: TLevel;
  Pairs: TCodePairs;
begin
  Result := 0;
  Head := -1;
  R := 0;
  while (R < Book.RowCount) and (R < 30) and (Head < 0) do
  begin
    NameCol := -1;
    LevelCol := -1;
    TypeCol := -1;
    CaptionCol := -1;
    CodeCol := -1;
    for C := 0 to Book.ColCount - 1 do
    begin
      K := Squash(CellStr(Book, R, C));
      if (K = '') or (Length(K) > 60) then
        Continue;
      if (Pos('deger', K) = 1) or (Pos('valuelabel', K) = 1) or (Pos('kodlar', K) > 0) then
        CodeCol := C
      else if (Pos('etiket', K) > 0) or (Pos('variablelabel', K) > 0) or (K = 'label') then
        CaptionCol := C
      else if (Pos('olcek', K) = 1) or (Pos('olcum', K) = 1) or (Pos('measure', K) = 1) or (Pos('level', K) > 0) then
        LevelCol := C
      else if (K = 'tip') or (K = 'tipi') or (K = 'tur') or (K = 'type') or (K = 'spsstipi') or (K = 'spssturu') then
        TypeCol := C
      else if (NameCol < 0) and ((Pos('degisken', K) = 1) or (Pos('variable', K) = 1) or (K = 'name')) then
        NameCol := C;
    end;
    if (NameCol >= 0) and ((LevelCol >= 0) or (CaptionCol >= 0) or (CodeCol >= 0)) then
      Head := R;
    Inc(R);
  end;
  if Head < 0 then
    Exit;
  for R := Head + 1 to Book.RowCount - 1 do
  begin
    K := Squash(CellStr(Book, R, NameCol));
    if K = '' then
      Continue;
    V := nil;
    for I := 0 to A.Count - 1 do
      if (V = nil) and ((Squash(A[I].Caption) = K) or (Squash(A[I].Name) = K)) then
        V := A[I];
    if V = nil then
      Continue;
    Inc(Result);
    { Kod kitabı "String" diyorsa yazı koda çevrilmez. }
    K := Squash(CellStr(Book, R, TypeCol));
    if V.TextCoded and ((K = 'string') or (K = 'metin') or (K = 'yazi')) then
    begin
      A.SetPlainText(V);
      { Kodlamayla ilgili uyarılar artık geçersiz. }
      A.DropWarnings(V);
    end;
    Pairs := ParseCodes(CellStr(Book, R, CodeCol));
    if Length(Pairs) > 0 then
      SetValueLabels(A, V, Pairs, Notes);
    if ParseLevel(CellStr(Book, R, LevelCol), L) and ((V.VarType <> vtString) or (L <> lvScale)) then
    begin
      V.Level := L;
      { "Scale" denen ve kodu verilmeyen sayı bir miktardır; etiket istenmez. }
      if (L = lvScale) and (Length(Pairs) = 0) and not V.TextCoded then
      begin
        V.Labels := nil;
        V.Keys.Clear;
      end;
    end;
    { En sonda: Caption eşleştirmede kullanılıyor. }
    T := CleanSpaces(CellStr(Book, R, CaptionCol));
    if T <> '' then
      V.Caption := T;
  end;
end;

function ApplyCodebook(A: TAnalysis; const FileName: string; Names: TStrings): Boolean;
var
  I, N: Integer;
  Book: TSheet;
  Dummy, Notes: TStringList;
begin
  Result := False;
  for I := 0 to Names.Count - 1 do
  begin
    if (Names[I] = A.Sheet.SheetName) or not LooksLikeCodebook(Names[I]) then
      Continue;
    Dummy := TStringList.Create;
    Notes := TStringList.Create;
    try
      Book := LoadSheet(FileName, Names[I], Dummy);
      try
        N := ApplySheet(A, Book, Notes);
      finally
        Book.Free;
      end;
      if N = 0 then
        Continue;
      Notes.Insert(0, Format('Kod kitabı bulundu: "%s" sayfasındaki bilgiler %d sütuna uygulandı.', [Names[I], N]));
      while Notes.Count > 0 do
      begin
        A.Warnings.Insert(0, Notes[Notes.Count - 1]);
        Notes.Delete(Notes.Count - 1);
      end;
      Exit(True);
    finally
      Dummy.Free;
      Notes.Free;
    end;
  end;
end;

procedure ApplyCodebookFile(A: TAnalysis; const FileName: string);
var
  Names: TStringList;
begin
  Names := TStringList.Create;
  try
    LoadSheet(FileName, '', Names).Free;
    if not ApplyCodebook(A, FileName, Names) then
      raise EUserError.Create('Bu dosyada sütunlarla eşleşen bir kod kitabı sayfası bulunamadı. '
        + 'Sayfa adında "Kod Kitabı", başlıklarında "Değişken Adı" ve "Etiket" geçmeli.');
  finally
    Names.Free;
  end;
end;

end.
