{ CSV / sekmeli metin okuyucu. Kodlamayı ve ayırıcıyı kendisi bulur. }
unit ssreadcsv;

{$mode objfpc}{$H+}{$codepage utf8}

interface

uses sssheet;

function ReadCsv(const Raw: RawByteString): TSheet;

implementation

uses SysUtils, sstext;

function DecodeText(const Raw: RawByteString; out EncodingName: string): string;
var
  U: UnicodeString;
  I, N: Integer;
  Big: Boolean;
begin
  if StartsWithBytes(Raw, [$EF, $BB, $BF]) then
  begin
    EncodingName := 'UTF-8';
    Exit(RawToString(Copy(Raw, 4, MaxInt)));
  end;
  if StartsWithBytes(Raw, [$FF, $FE]) or StartsWithBytes(Raw, [$FE, $FF]) then
  begin
    EncodingName := 'UTF-16';
    Big := Ord(Raw[1]) = $FE;
    N := (Length(Raw) - 2) div 2;
    SetLength(U, N);
    for I := 1 to N do
      if Big then
        U[I] := WideChar(Ord(Raw[2 * I + 1]) shl 8 or Ord(Raw[2 * I + 2]))
      else
        U[I] := WideChar(Ord(Raw[2 * I + 2]) shl 8 or Ord(Raw[2 * I + 1]));
    Exit(UTF8Encode(U));
  end;
  if IsValidUtf8(Raw) then
  begin
    EncodingName := 'UTF-8';
    Exit(RawToString(Raw));
  end;
  EncodingName := 'Windows-1254 (Türkçe)';
  Result := Cp1254ToUtf8(Raw);
end;

{ İlk satırlarda her satırda aynı sayıda geçen ayırıcıyı seçer. }
function GuessDelimiter(const S: string): Char;
const
  Cands: array[0..2] of Char = (';', #9, ',');
var
  K, I, Line, Count, First, Score, Best: Integer;
  Quoted: Boolean;
begin
  Result := ';';
  Best := 0;
  for K := 0 to High(Cands) do
  begin
    Line := 0;
    Count := 0;
    First := -1;
    Score := 0;
    Quoted := False;
    I := 1;
    while (I <= Length(S) + 1) and (Line < 20) do
    begin
      if (I <= Length(S)) and (S[I] = '"') then
        Quoted := not Quoted
      else if (I > Length(S)) or ((S[I] in [#10, #13]) and not Quoted) then
      begin
        if (I = 1) or (I > Length(S)) or not ((S[I] = #10) and (S[I - 1] = #13)) then
        begin
          if First < 0 then
            First := Count;
          if (Count > 0) and (Count = First) then
            Inc(Score, 100 + Count);
          Count := 0;
          Inc(Line);
        end;
      end
      else if (S[I] = Cands[K]) and not Quoted then
        Inc(Count);
      Inc(I);
    end;
    if Score > Best then
    begin
      Best := Score;
      Result := Cands[K];
    end;
  end;
end;

function ReadCsv(const Raw: RawByteString): TSheet;
var
  S, Field, Enc: string;
  Delim: Char;
  I, Start, Row, Col: Integer;
begin
  S := DecodeText(Raw, Enc);
  if Pos(Chr(0), S) > 0 then
    raise EUserError.Create('Bu dosya Excel ya da CSV dosyası değil.');
  Result := TSheet.Create;
  try
    Result.SheetName := 'CSV';
    I := 1;
    if (LowerCase(Copy(S, 1, 4)) = 'sep=') and (Length(S) > 5) then
    begin
      Delim := S[5];
      I := 6;
      while (I <= Length(S)) and (S[I] in [#10, #13]) do
        Inc(I);
    end
    else
      Delim := GuessDelimiter(S);
    Result.Notes.Add('CSV karakter kodlaması: ' + Enc);
    Row := 0;
    Col := 0;
    while I <= Length(S) do
    begin
      if S[I] = '"' then
      begin
        Field := '';
        Inc(I);
        while I <= Length(S) do
        begin
          Start := I;
          while (I <= Length(S)) and (S[I] <> '"') do
            Inc(I);
          Field := Field + Copy(S, Start, I - Start);
          Inc(I);
          if (I <= Length(S)) and (S[I] = '"') then
          begin
            Field := Field + '"';
            Inc(I);
          end
          else
            Break;
        end;
        Start := I;
      end
      else
      begin
        Field := '';
        Start := I;
      end;
      while (I <= Length(S)) and (S[I] <> Delim) and not (S[I] in [#10, #13]) do
        Inc(I);
      Field := Field + Copy(S, Start, I - Start);
      Result.Put(Row, Col, ckText, 0, Field);
      if I > Length(S) then
        Break;
      if S[I] = Delim then
        Inc(Col)
      else
      begin
        if (S[I] = #13) and (I < Length(S)) and (S[I + 1] = #10) then
          Inc(I);
        Inc(Row);
        Col := 0;
      end;
      Inc(I);
    end;
  except
    Result.Free;
    raise;
  end;
end;

end.
