{ KVKK: kişisel veri içerebilecek sütunları başlığından ve içeriğinden bulur.
  Yalnızca hatırlatmadır; bulgu olmaması sütunun kişisel veri içermediğini
  göstermez. }
unit sskvkk;

{$mode objfpc}{$H+}{$codepage utf8}

interface

uses sssheet;

{ Örneğin "telefon numarası". Bulgu yoksa boş döner. }
function PersonalReason(Sheet: TSheet; HeaderRow, Col: Integer; const Caption: string): string;
{ Kişiyi doğrudan gösteren ad, numara, adres gibi bilgiler. Bunlar kategori
  sayılıp syntax'a değer etiketi olarak yazılmaz. }
function IsDirectIdentifier(const Reason: string): Boolean;
function IsTcKimlik(const S: string): Boolean;

implementation

uses SysUtils, sstext;

type
  TRule = record
    Words: string;  { | ile ayrılmış. Sonu * olan kelime başı eşleşir;
                      başı = olan başlığın tamamı olmalı ("Okul adı" takılmasın). }
    Reason: string;
  end;

const
  Special = ' (özel nitelikli kişisel veri)';
  Rules: array[0..16] of TRule = (
    (Words: 'soyad*|adiniz|isminiz|=ad|=adi|=isim|=ismi'; Reason: 'ad soyad'),
    (Words: 'tc|tckn|kimlik|pasaport'; Reason: 'kimlik numarası'),
    (Words: 'telefon*|gsm|cep'; Reason: 'telefon numarası'),
    (Words: 'eposta*|posta|mail*|email*'; Reason: 'e-posta adresi'),
    (Words: 'adres*'; Reason: 'adres'),
    (Words: 'iban'; Reason: 'IBAN'),
    (Words: 'plaka*'; Reason: 'plaka'),
    (Words: 'dogum'; Reason: 'doğum bilgisi'),
    (Words: 'sicil'; Reason: 'sicil numarası'),
    (Words: 'din|dini|dininiz|mezhep*|inanc*'; Reason: 'din, mezhep veya inanç' + Special),
    (Words: 'etnik|irk|irki|irkiniz'; Reason: 'ırk veya etnik köken' + Special),
    (Words: 'siyasi|parti|partisi'; Reason: 'siyasi düşünce' + Special),
    (Words: 'saglik*|hastalik*|hastalig*|kronik|engel|engelli|engeli|ilac*|tani|tanisi|teshis*|ameliyat*|hamile*|gebe*';
      Reason: 'sağlık bilgisi' + Special),
    (Words: 'cinsel'; Reason: 'cinsel hayat' + Special),
    (Words: 'sendika*|dernek*|vakif'; Reason: 'dernek, vakıf veya sendika üyeliği' + Special),
    (Words: 'sabika*|mahkumiyet*|mahkum'; Reason: 'ceza mahkûmiyeti' + Special),
    (Words: 'biyometrik|genetik|parmak'; Reason: 'biyometrik veya genetik veri' + Special));

function IsDirectIdentifier(const Reason: string): Boolean;
begin
  Result := (Reason <> '') and (Pos(Special, Reason) = 0) and (Reason <> 'doğum bilgisi');
end;

function AllDigits(const S: string): Boolean;
var
  I: Integer;
begin
  Result := S <> '';
  for I := 1 to Length(S) do
    Result := Result and (S[I] in ['0'..'9']);
end;

function IsTcKimlik(const S: string): Boolean;
var
  D: array[1..11] of Integer;
  I, Odd, Even: Integer;
begin
  Result := False;
  if (Length(S) <> 11) or not AllDigits(S) or (S[1] = '0') then
    Exit;
  for I := 1 to 11 do
    D[I] := Ord(S[I]) - 48;
  Odd := D[1] + D[3] + D[5] + D[7] + D[9];
  Even := D[2] + D[4] + D[6] + D[8];
  Result := (((Odd * 7 - Even) mod 10 + 10) mod 10 = D[10])
    and ((Odd + Even + D[10]) mod 10 = D[11]);
end;

function IsPhone(const S: string): Boolean;
var
  T: string;
  I: Integer;
begin
  T := '';
  for I := 1 to Length(S) do
    if S[I] in ['0'..'9'] then
      T := T + S[I]
    else if not (S[I] in [' ', '-', '(', ')', '+', '/', '.']) then
      Exit(False);
  if Copy(T, 1, 2) = '90' then
    Delete(T, 1, 2);
  if Copy(T, 1, 1) = '0' then
    Delete(T, 1, 1);
  Result := (Length(T) = 10) and (T[1] = '5');
end;

function IsEmail(const S: string): Boolean;
var
  P: Integer;
begin
  P := Pos('@', S);
  Result := (P > 1) and (Pos('.', S, P) > P + 1) and (Pos(' ', S) = 0);
end;

function IsIban(const S: string): Boolean;
var
  T: string;
begin
  T := UpperCase(StringReplace(S, ' ', '', [rfReplaceAll]));
  Result := (Length(T) = 26) and (Copy(T, 1, 2) = 'TR') and AllDigits(Copy(T, 3, 24));
end;

function MatchHeader(const Caption: string): string;
var
  H, List, W: string;
  I, P: Integer;
  Hit: Boolean;
begin
  Result := '';
  H := StringReplace(AsciiKey(Caption), 'e-posta', 'eposta', [rfReplaceAll]);
  H := StringReplace(H, 'e-mail', 'email', [rfReplaceAll]);
  for I := 1 to Length(H) do
    if not (H[I] in ['a'..'z', '0'..'9']) then
      H[I] := ' ';
  H := ' ' + CleanSpaces(H) + ' ';
  for I := 0 to High(Rules) do
  begin
    List := Rules[I].Words + '|';
    while List <> '' do
    begin
      P := Pos('|', List);
      W := Copy(List, 1, P - 1);
      Delete(List, 1, P);
      if W[1] = '=' then
        Hit := H = ' ' + Copy(W, 2, MaxInt) + ' '
      else if W[Length(W)] = '*' then
        Hit := Pos(' ' + Copy(W, 1, Length(W) - 1), H) > 0
      else
        Hit := Pos(' ' + W + ' ', H) > 0;
      if Hit then
        Exit(Rules[I].Reason);
    end;
  end;
end;

function PersonalReason(Sheet: TSheet; HeaderRow, Col: Integer; const Caption: string): string;
var
  R, N, Tc, Phone, Mail, Iban: Integer;
  C: TCell;
  T: string;
begin
  N := 0;
  Tc := 0;
  Phone := 0;
  Mail := 0;
  Iban := 0;
  for R := HeaderRow + 1 to Sheet.RowCount - 1 do
  begin
    C := Sheet.Cell(R, Col);
    case C.Kind of
      ckText: T := CleanSpaces(C.Text);
      ckNumber:
        if C.Num < 5e9 then
          T := '' { telefon ya da kimlik numarası olamayacak kadar küçük }
        else
          T := NumToStr(C.Num);
    else
      Continue;
    end;
    Inc(N);
    if IsTcKimlik(T) then
      Inc(Tc)
    else if IsPhone(T) then
      Inc(Phone)
    else if IsEmail(T) then
      Inc(Mail)
    else if IsIban(T) then
      Inc(Iban);
  end;
  { Tek tük eşleşme bile sütunda kişisel veri olduğunu gösterir; sayılarda
    rastlantıyı elemek için en az beşte bir aranır. }
  if Mail > 0 then
    Result := 'e-posta adresi'
  else if Iban > 0 then
    Result := 'IBAN'
  else if Tc * 5 > N then
    Result := 'T.C. kimlik numarası'
  else if Phone * 5 > N then
    Result := 'telefon numarası'
  else
    Result := MatchHeader(Caption);
end;

end.
