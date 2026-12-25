{ Metin yardımcıları: Türkçe harf dönüşümü, sıralama ve Windows-1254 kodlaması.
  Programdaki bütün metinler UTF-8 tutulur. }
unit sstext;

{$mode objfpc}{$H+}{$codepage utf8}

interface

function TrLower(const S: string): string;
{ Baştaki/sondaki boşlukları atar, satır sonu ve art arda boşlukları tek boşluk yapar. }
function CleanSpaces(const S: string): string;
{ "Kadın", "KADIN " ve "kadın" için aynı anahtarı verir. }
function FoldKey(const S: string): string;
{ Türkçe harfleri de atar: "Kadin" ile "Kadın" aynı olur. Yalnızca uyarı için kullanılır. }
function AsciiKey(const S: string): string;
{ Türk alfabesine göre karşılaştırma. }
function TrCompare(const A, B: string): Integer;
function IsValidUtf8(const S: RawByteString): Boolean;
{ Karşılığı olmayan karakterler '?' olur ve Lost artar. }
function Utf8ToCp1254(const S: string; var Lost: Integer): RawByteString;
function Cp1254ToUtf8(const S: RawByteString): string;
{ En çok MaxBytes bayt; karakterin ortasından kesmez. }
function TruncateUtf8(const S: string; MaxBytes: Integer): string;
function RawToString(const S: RawByteString): string;
{ S'nin başındaki baytlar B'ye eşit mi? Kaynak UTF-8 olduğu için #$EF gibi
  sabitler bayt değil harf sayılır; ikili karşılaştırma bununla yapılır. }
function StartsWithBytes(const S: RawByteString; const B: array of Byte): Boolean;

implementation

uses SysUtils;

const
  { Windows-1254, 0x80..0x9F. 0 = tanımsız. }
  Cp80: array[$80..$9F] of Word = (
    $20AC, 0, $201A, $0192, $201E, $2026, $2020, $2021,
    $02C6, $2030, $0160, $2039, $0152, 0, 0, 0,
    0, $2018, $2019, $201C, $201D, $2022, $2013, $2014,
    $02DC, $2122, $0161, $203A, $0153, 0, 0, $0178);

function StartsWithBytes(const S: RawByteString; const B: array of Byte): Boolean;
var
  I: Integer;
begin
  Result := Length(S) >= Length(B);
  for I := 0 to High(B) do
    if not Result then
      Exit
    else
      Result := Ord(S[I + 1]) = B[I];
end;

function RawToString(const S: RawByteString): string;
var
  R: RawByteString;
begin
  R := S;
  SetCodePage(R, CP_UTF8, False);
  Result := R;
end;

function LowerChar(C: WideChar): WideChar;
begin
  case Ord(C) of
    Ord('I'): Result := WideChar($0131);
    $0130: Result := 'i';
    $011E, $015E: Result := WideChar(Ord(C) + 1);
    Ord('A')..Ord('H'), Ord('J')..Ord('Z'),
    $00C0..$00D6, $00D8..$00DE: Result := WideChar(Ord(C) + 32);
  else
    Result := C;
  end;
end;

function TrLower(const S: string): string;
var
  U: UnicodeString;
  I: Integer;
begin
  U := UTF8Decode(S);
  for I := 1 to Length(U) do
    U[I] := LowerChar(U[I]);
  Result := UTF8Encode(U);
end;

{ Çoğu hücre zaten temizdir; dönüştürmeden anlamak okumayı hızlandırır.
  C2, E2, EF: bölünmez boşluk gibi özel boşlukların UTF-8 ilk baytları. }
function IsClean(const S: string): Boolean;
var
  I: Integer;
begin
  if S = '' then
    Exit(True);
  if (S[1] = ' ') or (S[Length(S)] = ' ') then
    Exit(False);
  for I := 1 to Length(S) do
    case Ord(S[I]) of
      0..31, $7F, $C2, $E2, $EF: Exit(False);
      32: if S[I + 1] = ' ' then
          Exit(False);
    end;
  Result := True;
end;

function CleanSpaces(const S: string): string;
var
  U, R: UnicodeString;
  I: Integer;
  Pending: Boolean;
begin
  if IsClean(S) then
    Exit(S);
  U := UTF8Decode(S);
  R := '';
  Pending := False;
  for I := 1 to Length(U) do
    case Ord(U[I]) of
      0..32, $7F, $A0, $2028, $2029: Pending := R <> '';
      $200B, $FEFF: ;
    else
      begin
        if Pending then
          R := R + ' ';
        Pending := False;
        R := R + U[I];
      end;
    end;
  Result := UTF8Encode(R);
end;

function FoldKey(const S: string): string;
begin
  Result := TrLower(CleanSpaces(S));
end;

function AsciiKey(const S: string): string;
var
  U: UnicodeString;
  I: Integer;
begin
  U := UTF8Decode(FoldKey(S));
  for I := 1 to Length(U) do
    case Ord(U[I]) of
      $0131, $00EC..$00EF: U[I] := 'i';
      $011F: U[I] := 'g';
      $015F: U[I] := 's';
      $00E7: U[I] := 'c';
      $00F2..$00F6: U[I] := 'o';
      $00F9..$00FC: U[I] := 'u';
      $00E0..$00E5: U[I] := 'a';
      $00E8..$00EB: U[I] := 'e';
      $00F1: U[I] := 'n';
    end;
  Result := UTF8Encode(U);
end;

function Weight(C: WideChar): Integer;
const
  Alphabet: UnicodeString = 'aâbcçdefgğhıiîjklmnoöpqrsştuûüvwxyz';
var
  P: Integer;
begin
  P := Pos(C, Alphabet);
  if P > 0 then
    Result := 1000 + P
  else if Ord(C) < 128 then
    Result := Ord(C)
  else
    Result := 2000 + Ord(C);
end;

function TrCompare(const A, B: string): Integer;
var
  X, Y: UnicodeString;
  I: Integer;
begin
  X := UTF8Decode(FoldKey(A));
  Y := UTF8Decode(FoldKey(B));
  I := 1;
  while (I <= Length(X)) and (I <= Length(Y)) do
  begin
    Result := Weight(X[I]) - Weight(Y[I]);
    if Result <> 0 then
      Exit;
    Inc(I);
  end;
  Result := Length(X) - Length(Y);
end;

function IsValidUtf8(const S: RawByteString): Boolean;
var
  I, N, K: Integer;
  B: Byte;
begin
  Result := False;
  I := 1;
  while I <= Length(S) do
  begin
    B := Ord(S[I]);
    case B of
      0..$7F: N := 0;
      $C2..$DF: N := 1;
      $E0..$EF: N := 2;
      $F0..$F4: N := 3;
    else
      Exit;
    end;
    if I + N > Length(S) then
      Exit;
    for K := 1 to N do
      if (Ord(S[I + K]) and $C0) <> $80 then
        Exit;
    Inc(I, N + 1);
  end;
  Result := True;
end;

function Utf8ToCp1254(const S: string; var Lost: Integer): RawByteString;
var
  U: UnicodeString;
  I, K, N: Integer;
  W: Word;
  B: Byte;
begin
  U := UTF8Decode(S);
  Result := '';
  SetLength(Result, Length(U));
  N := 0;
  for I := 1 to Length(U) do
  begin
    W := Ord(U[I]);
    if (W >= $DC00) and (W <= $DFFF) then
      Continue; { çiftin ikinci yarısı; ilki '?' oldu }
    B := 0;
    case W of
      $011E: B := $D0;
      $0130: B := $DD;
      $015E: B := $DE;
      $011F: B := $F0;
      $0131: B := $FD;
      $015F: B := $FE;
      $D0, $DD, $DE, $F0, $FD, $FE: ;
      1..$7F, $A0..$CF, $D1..$DC, $DF..$EF, $F1..$FC, $FF: B := W;
    else
      for K := Low(Cp80) to High(Cp80) do
        if Cp80[K] = W then
          B := K;
    end;
    if B = 0 then
    begin
      B := Ord('?');
      Inc(Lost);
    end;
    Inc(N);
    Result[N] := AnsiChar(B);
  end;
  SetLength(Result, N);
end;

function Cp1254ToUtf8(const S: RawByteString): string;
var
  U: UnicodeString;
  I: Integer;
  W: Word;
begin
  SetLength(U, Length(S));
  for I := 1 to Length(S) do
  begin
    W := Ord(S[I]);
    case W of
      $80..$9F:
        begin
          W := Cp80[W];
          if W = 0 then
            W := $FFFD;
        end;
      $D0: W := $011E;
      $DD: W := $0130;
      $DE: W := $015E;
      $F0: W := $011F;
      $FD: W := $0131;
      $FE: W := $015F;
    end;
    U[I] := WideChar(W);
  end;
  Result := UTF8Encode(U);
end;

function TruncateUtf8(const S: string; MaxBytes: Integer): string;
var
  N: Integer;
begin
  if Length(S) <= MaxBytes then
    Exit(S);
  N := MaxBytes;
  while (N > 0) and ((Ord(S[N + 1]) and $C0) = $80) do
    Dec(N);
  Result := TrimRight(Copy(S, 1, N));
end;

end.
