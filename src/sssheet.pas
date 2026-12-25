{ Okunan sayfanın bellekteki hali. Satır ve sütun numaraları 0'dan başlar. }
unit sssheet;

{$mode objfpc}{$H+}{$codepage utf8}

interface

uses SysUtils, Classes;

type
  { Kullanıcıya olduğu gibi gösterilebilecek hata. }
  EUserError = class(Exception);

  TCellKind = (ckEmpty, ckNumber, ckText, ckDate, ckBool, ckError);

  TCell = record
    Kind: TCellKind;
    Num: Double;   { sayı, Excel tarih seri numarası veya 0/1 }
    Text: string;
  end;

  TSheet = class
  private
    FRows: array of array of TCell;
    FRowCount, FColCount: Integer;
    FColUsed: array of Boolean;
  public
    SheetName: string;
    Notes: TStringList;
    constructor Create;
    destructor Destroy; override;
    procedure Put(Row, Col: Integer; Kind: TCellKind; Num: Double; const Text: string);
    function Cell(Row, Col: Integer): TCell;
    function RowIsEmpty(Row: Integer): Boolean;
    { Uçta unutulmuş tek hücre binlerce boş sütunu taratmasın. }
    function ColUsed(Col: Integer): Boolean;
    { Satırdaki son dolu hücrenin sırası + 1. }
    function RowLength(Row: Integer): Integer;
    property RowCount: Integer read FRowCount;
    property ColCount: Integer read FColCount;
  end;

{ 'dd.mm.yyyy hh:nn' gibi bir Excel biçiminin tarih/saat olup olmadığı. }
function IsDateFormat(Id: Integer; const Code: string): Boolean;

{ Bilgisayarın bölge ayarından bağımsız, noktalı yazım. }
function NumToStr(V: Double): string;

implementation

uses sstext;

var
  DotFormat: TFormatSettings;

function NumToStr(V: Double): string;
begin
  if (Abs(V) < 1e15) and (Frac(V) = 0) then
    Result := IntToStr(Trunc(V)) { hızlı yol: hücrelerin çoğu tam sayı }
  else
    Result := FloatToStr(V, DotFormat);
end;

constructor TSheet.Create;
begin
  Notes := TStringList.Create;
end;

destructor TSheet.Destroy;
begin
  Notes.Free;
  inherited Destroy;
end;

procedure TSheet.Put(Row, Col: Integer; Kind: TCellKind; Num: Double; const Text: string);
begin
  if (Row < 0) or (Col < 0) or (Row > 1048575) or (Col > 16383) then
    raise EUserError.Create('Dosyada geçersiz bir hücre adresi var; dosya bozuk olabilir.');
  if (Kind = ckText) and (CleanSpaces(Text) = '') then
    Exit;
  if Kind = ckEmpty then
    Exit;
  if Row >= Length(FRows) then
    SetLength(FRows, (Row + 1) + (Row div 2) + 16);
  if Col >= Length(FRows[Row]) then
    SetLength(FRows[Row], Col + 1);
  if Col >= Length(FColUsed) then
    SetLength(FColUsed, Col + 1);
  FColUsed[Col] := True;
  FRows[Row][Col].Kind := Kind;
  FRows[Row][Col].Num := Num;
  FRows[Row][Col].Text := Text;
  if Row >= FRowCount then
    FRowCount := Row + 1;
  if Col >= FColCount then
    FColCount := Col + 1;
end;

function TSheet.Cell(Row, Col: Integer): TCell;
begin
  Result := Default(TCell);
  if (Row >= 0) and (Row < FRowCount) and (Col >= 0) and (Col < Length(FRows[Row])) then
    Result := FRows[Row][Col];
end;

function TSheet.ColUsed(Col: Integer): Boolean;
begin
  Result := (Col >= 0) and (Col < Length(FColUsed)) and FColUsed[Col];
end;

function TSheet.RowLength(Row: Integer): Integer;
begin
  Result := 0;
  if (Row >= 0) and (Row < FRowCount) then
    Result := Length(FRows[Row]);
end;

function TSheet.RowIsEmpty(Row: Integer): Boolean;
var
  C: Integer;
begin
  for C := 0 to High(FRows[Row]) do
    if FRows[Row][C].Kind <> ckEmpty then
      Exit(False);
  Result := True;
end;

function IsDateFormat(Id: Integer; const Code: string): Boolean;
var
  I: Integer;
  Inner: string;
begin
  case Id of
    14..22, 27..36, 45..47, 50..58: Exit(True);
    0..13, 37..44, 48, 49: Exit(False);
  end;
  Result := False;
  I := 1;
  while I <= Length(Code) do
  begin
    case Code[I] of
      '"':
        begin
          Inc(I);
          while (I <= Length(Code)) and (Code[I] <> '"') do
            Inc(I);
        end;
      '\', '_', '*': Inc(I);
      '[':
        begin
          Inner := '';
          Inc(I);
          while (I <= Length(Code)) and (Code[I] <> ']') do
          begin
            Inner := Inner + LowerCase(Code[I]);
            Inc(I);
          end;
          if (Inner = 'h') or (Inner = 'hh') or (Inner = 'm') or (Inner = 'mm')
            or (Inner = 's') or (Inner = 'ss') then
            Exit(True);
        end;
      ';': Exit(False);
      'd', 'D', 'm', 'M', 'y', 'Y', 'h', 'H', 's', 'S': Exit(True);
    end;
    Inc(I);
  end;
end;

initialization
  DotFormat := DefaultFormatSettings;
  DotFormat.DecimalSeparator := '.';
end.
