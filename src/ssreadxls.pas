{ Eski .xls okuyucu (Excel 97-2003, BIFF8). Excel kurulu olması gerekmez. }
unit ssreadxls;

{$mode objfpc}{$H+}{$codepage utf8}

interface

uses Classes, sssheet;

function ReadXls(const Raw: RawByteString; const Wanted: string; Names: TStrings): TSheet;

implementation

uses SysUtils, sstext, ssreadxlsx;

const
  EndOfChain = $FFFFFFFE;
  Broken = 'Bu .xls dosyası bozuk görünüyor. Excel''de açıp .xlsx olarak kaydetmeyi dene.';

function U16(const S: RawByteString; Ofs: Int64): Cardinal;
begin
  if (Ofs < 0) or (Ofs + 2 > Length(S)) then
    raise EUserError.Create(Broken);
  Result := Ord(S[Ofs + 1]) or (Ord(S[Ofs + 2]) shl 8);
end;

function U32(const S: RawByteString; Ofs: Int64): Cardinal;
begin
  Result := U16(S, Ofs) or (U16(S, Ofs + 2) shl 16);
end;

function F64(const S: RawByteString; Ofs: Int64): Double;
var
  Q: QWord;
begin
  Q := QWord(U32(S, Ofs)) or (QWord(U32(S, Ofs + 4)) shl 32);
  Move(Q, Result, 8);
end;

{ OLE kapsayıcısından "Workbook" akışını çıkarır. }
function ExtractWorkbook(const Raw: RawByteString): RawByteString;
var
  SecSize, MiniSize: Integer;
  Fat, MiniFat: array of Cardinal;

  function Sector(N: Cardinal): RawByteString;
  begin
    if (Int64(N) + 1) * SecSize >= Length(Raw) then
      raise EUserError.Create(Broken);
    Result := Copy(Raw, (Int64(N) + 1) * SecSize + 1, SecSize);
    { son sektör kısa olabilir }
    while Length(Result) < SecSize do
      Result := Result + #0;
  end;

  function Chain(Start: Cardinal): RawByteString;
  var
    N: Cardinal;
    Count, Used: Integer;
    Part: RawByteString;
  begin
    Result := '';
    Used := 0;
    Count := 0;
    N := Start;
    while N < $FFFFFFFA do
    begin
      if (N >= Cardinal(Length(Fat))) or (Count > Length(Fat)) then
        raise EUserError.Create(Broken);
      Part := Sector(N);
      if Used + SecSize > Length(Result) then
        SetLength(Result, 2 * Length(Result) + SecSize);
      Move(Part[1], Result[Used + 1], SecSize);
      Inc(Used, SecSize);
      Inc(Count);
      N := Fat[N];
    end;
    SetLength(Result, Used);
  end;

  procedure AddFat(N: Cardinal);
  var
    S: RawByteString;
    I, Base: Integer;
  begin
    S := Sector(N);
    Base := Length(Fat);
    SetLength(Fat, Base + SecSize div 4);
    for I := 0 to SecSize div 4 - 1 do
      Fat[Base + I] := U32(S, I * 4);
  end;

var
  I, K, Guard, NameLen: Integer;
  N, DirStart, MiniStart, DifStart, Size, Cutoff: Cardinal;
  Dir, Root, S, Mini: RawByteString;
  EntryName: string;
  Found, IsMini: Boolean;
begin
  SecSize := 1 shl (U16(Raw, 30) and 15);
  MiniSize := 1 shl (U16(Raw, 32) and 15);
  if (SecSize < 512) or (MiniSize < 16) then
    raise EUserError.Create(Broken);
  DirStart := U32(Raw, 48);
  Cutoff := U32(Raw, 56);
  MiniStart := U32(Raw, 60);
  DifStart := U32(Raw, 68);
  Fat := nil;
  for I := 0 to 108 do
  begin
    N := U32(Raw, 76 + I * 4);
    if N < $FFFFFFFA then
      AddFat(N);
  end;
  Guard := 0;
  while DifStart < $FFFFFFFA do
  begin
    S := Sector(DifStart);
    for I := 0 to SecSize div 4 - 2 do
    begin
      N := U32(S, I * 4);
      if N < $FFFFFFFA then
        AddFat(N);
    end;
    DifStart := U32(S, SecSize - 4);
    Inc(Guard);
    if Guard > 10000 then
      raise EUserError.Create(Broken);
  end;

  Dir := Chain(DirStart);
  Found := False;
  Root := '';
  Result := '';
  IsMini := False;
  N := EndOfChain;
  Size := 0;
  for I := 0 to Length(Dir) div 128 - 1 do
  begin
    NameLen := U16(Dir, I * 128 + 64);
    if (NameLen < 2) or (NameLen > 64) then
      Continue;
    EntryName := '';
    for K := 0 to NameLen div 2 - 2 do
      EntryName := EntryName + Chr(U16(Dir, I * 128 + K * 2) and $7F);
    if EntryName = 'EncryptedPackage' then
      raise EUserError.Create('Bu dosya parola korumalı. Excel''de parolasını kaldırıp yeniden dene.');
    if Ord(Dir[I * 128 + 67]) = 5 then
      Root := Chain(U32(Dir, I * 128 + 116))
    else if (EntryName = 'Workbook') and not Found then
    begin
      Found := True;
      N := U32(Dir, I * 128 + 116);
      Size := U32(Dir, I * 128 + 120);
      IsMini := Size < Cutoff;
    end
    else if EntryName = 'Book' then
      raise EUserError.Create('Bu dosya çok eski bir Excel biçiminde (Excel 95 veya öncesi). '
        + 'Excel''de açıp .xlsx olarak kaydet.');
  end;
  if not Found then
    raise EUserError.Create('Bu dosya bir Excel çalışma kitabı değil.');
  if not IsMini then
    Result := Chain(N)
  else
  begin
    Mini := Chain(MiniStart);
    SetLength(MiniFat, Length(Mini) div 4);
    for I := 0 to High(MiniFat) do
      MiniFat[I] := U32(Mini, I * 4);
    Guard := 0;
    while N < $FFFFFFFA do
    begin
      if (N >= Cardinal(Length(MiniFat))) or (Guard > Length(MiniFat)) then
        raise EUserError.Create(Broken);
      Result := Result + Copy(Root, Int64(N) * MiniSize + 1, MiniSize);
      N := MiniFat[N];
      Inc(Guard);
    end;
  end;
  if Cardinal(Length(Result)) > Size then
    SetLength(Result, Size);
end;

type
  { SST kaydı CONTINUE kayıtlarına bölünür; metin bölünürse yeni parçanın
    ilk baytı karakter genişliğini yeniden bildirir. }
  TChunkReader = class
    Chunks: array of RawByteString;
    Index, Ofs: Integer;
    procedure Add(const S: RawByteString);
    function Byte1: Byte;
    function Word2: Cardinal;
    procedure Skip(N: Int64);
    function Chars(Count: Integer; Wide: Boolean): string;
    function LongString: string;
  end;

procedure TChunkReader.Add(const S: RawByteString);
begin
  SetLength(Chunks, Length(Chunks) + 1);
  Chunks[High(Chunks)] := S;
end;

function TChunkReader.Byte1: Byte;
begin
  while (Index < Length(Chunks)) and (Ofs >= Length(Chunks[Index])) do
  begin
    Inc(Index);
    Ofs := 0;
  end;
  if Index >= Length(Chunks) then
    raise EUserError.Create(Broken);
  Inc(Ofs);
  Result := Ord(Chunks[Index][Ofs]);
end;

function TChunkReader.Word2: Cardinal;
begin
  Result := Byte1;
  Result := Result or (Cardinal(Byte1) shl 8);
end;

procedure TChunkReader.Skip(N: Int64);
begin
  while N > 0 do
  begin
    Byte1;
    Dec(N);
  end;
end;

function TChunkReader.Chars(Count: Integer; Wide: Boolean): string;
var
  U: UnicodeString;
  I: Integer;
begin
  SetLength(U, Count);
  for I := 1 to Count do
  begin
    if (Index < Length(Chunks)) and (Ofs >= Length(Chunks[Index])) then
      Wide := (Byte1 and 1) <> 0;
    if Wide then
      U[I] := WideChar(Word2)
    else
      U[I] := WideChar(Byte1);
  end;
  Result := UTF8Encode(U);
end;

function TChunkReader.LongString: string;
var
  Count: Integer;
  Flags: Byte;
  Runs, Ext: Cardinal;
begin
  Count := Word2;
  Flags := Byte1;
  Runs := 0;
  Ext := 0;
  if (Flags and 8) <> 0 then
    Runs := Word2;
  if (Flags and 4) <> 0 then
  begin
    Ext := Word2;
    Ext := Ext or (Word2 shl 16);
  end;
  Result := Chars(Count, (Flags and 1) <> 0);
  Skip(Int64(Runs) * 4 + Ext);
end;

function DecodeRK(V: Cardinal): Double;
var
  Q: QWord;
begin
  if (V and 2) <> 0 then
    Result := SarLongint(LongInt(V), 2)
  else
  begin
    Q := QWord(V and $FFFFFFFC) shl 32;
    Move(Q, Result, 8);
  end;
  if (V and 1) <> 0 then
    Result := Result / 100;
end;

function ReadXls(const Raw: RawByteString; const Wanted: string; Names: TStrings): TSheet;
var
  WB, Data: RawByteString;
  P: Int64;
  Id: Cardinal;
  DateXf: array of Boolean;
  XfFmt: array of Integer;
  Formats, Shared: TStringList;
  Offsets: array of Cardinal;
  Shift1904: Double;
  I: Integer;

  function NextRecord: Boolean;
  var
    Len: Cardinal;
  begin
    if P + 4 > Length(WB) then
      Exit(False);
    Id := U16(WB, P);
    Len := U16(WB, P + 2);
    Data := Copy(WB, P + 5, Len);
    Inc(P, 4 + Len);
    Result := True;
  end;

  { Kayıttaki ve devamındaki metin. ShortLen: uzunluk tek bayt. }
  function TextAt(Ofs: Integer; ShortLen: Boolean): string;
  var
    R: TChunkReader;
    N: Integer;
  begin
    R := TChunkReader.Create;
    try
      R.Add(Copy(Data, Ofs + 1, MaxInt));
      while (P + 4 <= Length(WB)) and (U16(WB, P) = $3C) do
      begin
        NextRecord;
        R.Add(Data);
      end;
      if ShortLen then
      begin
        N := R.Byte1;
        Result := R.Chars(N, (R.Byte1 and 1) <> 0);
      end
      else
        Result := R.LongString;
    finally
      R.Free;
    end;
  end;

  procedure ReadSST;
  var
    R: TChunkReader;
    N: Cardinal;
  begin
    R := TChunkReader.Create;
    try
      N := U32(Data, 4);
      R.Add(Copy(Data, 9, MaxInt));
      while (P + 4 <= Length(WB)) and (U16(WB, P) = $3C) do
      begin
        NextRecord;
        R.Add(Data);
      end;
      while N > 0 do
      begin
        Shared.Add(R.LongString);
        Dec(N);
      end;
    finally
      R.Free;
    end;
  end;

  procedure ReadGlobals;
  var
    First: Boolean;
  begin
    First := True;
    while NextRecord do
    begin
      if First then
      begin
        if (Id <> $809) or (U16(Data, 0) <> $600) then
          raise EUserError.Create('Bu .xls sürümü desteklenmiyor. Excel''de açıp .xlsx olarak kaydet.');
        First := False;
      end;
      case Id of
        $2F: raise EUserError.Create('Bu dosya parola korumalı. Excel''de parolasını kaldırıp yeniden dene.');
        $22: if U16(Data, 0) = 1 then
            Shift1904 := 1462;
        $85:
          if (U16(Data, 4) shr 8) = 0 then { yalnızca çalışma sayfaları, grafikler değil }
          begin
            SetLength(Offsets, Length(Offsets) + 1);
            Offsets[High(Offsets)] := U32(Data, 0);
            Names.Add(TextAt(6, True));
          end;
        $41E:
          begin
            I := U16(Data, 0);
            Formats.Values[IntToStr(I)] := TextAt(2, False);
          end;
        $E0:
          begin
            SetLength(XfFmt, Length(XfFmt) + 1);
            XfFmt[High(XfFmt)] := U16(Data, 2);
          end;
        $FC: ReadSST;
        $0A: Break;
      end;
    end;
  end;

  procedure PutNumber(Row, Col: Integer; Xf: Cardinal; V: Double);
  begin
    if (Xf < Cardinal(Length(DateXf))) and DateXf[Xf] then
      Result.Put(Row, Col, ckDate, V + Shift1904, '')
    else
      Result.Put(Row, Col, ckNumber, V, '');
  end;

  procedure ReadCells;
  var
    Depth, Row, Col, K, FRow, FCol: Integer;
    N: Cardinal;
  begin
    Depth := 0;
    FRow := -1;
    FCol := -1;
    while NextRecord do
    begin
      case Id of
        $809: Inc(Depth);
        $0A:
          begin
            Dec(Depth);
            if Depth <= 0 then
              Break;
          end;
      end;
      if Depth <> 1 then
        Continue; { sayfaya gömülü grafik }
      case Id of
        $203, $27E, $BD, $FD, $204, $06, $205:
          begin
            Row := U16(Data, 0);
            Col := U16(Data, 2);
          end;
      end;
      case Id of
        $203: PutNumber(Row, Col, U16(Data, 4), F64(Data, 6));
        $27E: PutNumber(Row, Col, U16(Data, 4), DecodeRK(U32(Data, 6)));
        $BD:
          for K := 0 to (Length(Data) - 6) div 6 - 1 do
            PutNumber(Row, Col + K, U16(Data, 4 + K * 6), DecodeRK(U32(Data, 6 + K * 6)));
        $FD:
          begin
            N := U32(Data, 6);
            if N < Cardinal(Shared.Count) then
              Result.Put(Row, Col, ckText, 0, Shared[N]);
          end;
        $204: Result.Put(Row, Col, ckText, 0, TextAt(6, False));
        $205:
          if (U16(Data, 6) shr 8) <> 0 then
            Result.Put(Row, Col, ckError, 0, '')
          else
            Result.Put(Row, Col, ckBool, U16(Data, 6) and $FF, '');
        $06:
          if U16(Data, 12) <> $FFFF then
            PutNumber(Row, Col, U16(Data, 4), F64(Data, 6))
          else
            case U16(Data, 6) and $FF of
              0:
                begin
                  FRow := Row;
                  FCol := Col;
                end;
              1: Result.Put(Row, Col, ckBool, U16(Data, 8) and $FF, '');
              2: Result.Put(Row, Col, ckError, 0, '');
            end;
        $207:
          if FRow >= 0 then
          begin
            Result.Put(FRow, FCol, ckText, 0, TextAt(0, False));
            FRow := -1;
          end;
      end;
    end;
  end;

var
  Idx: Integer;
begin
  WB := ExtractWorkbook(Raw);
  Result := nil;
  P := 0;
  Shift1904 := 0;
  Offsets := nil;
  XfFmt := nil;
  Formats := TStringList.Create;
  Shared := TStringList.Create;
  try
    ReadGlobals;
    SetLength(DateXf, Length(XfFmt));
    for I := 0 to High(XfFmt) do
      DateXf[I] := IsDateFormat(XfFmt[I], Formats.Values[IntToStr(XfFmt[I])]);
    Idx := FindSheet(Wanted, Names);
    Result := TSheet.Create;
    Result.SheetName := Names[Idx];
    P := Offsets[Idx];
    try
      ReadCells;
    except
      FreeAndNil(Result);
      raise;
    end;
  finally
    Formats.Free;
    Shared.Free;
  end;
end;

end.
