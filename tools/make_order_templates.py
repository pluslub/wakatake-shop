import sys
import openpyxl
from openpyxl.styles import Font, Alignment, Border, Side, PatternFill
from openpyxl.utils import get_column_letter

OUT = sys.argv[1]
FONT = '游ゴシック'
thin = Side(style='thin')
thick = Side(style='medium')
B = Border(left=thin, right=thin, top=thin, bottom=thin)
HEAD_FILL = PatternFill('solid', fgColor='D9E1F2')
QTY_FILL = PatternFill('solid', fgColor='FFF2CC')
C = Alignment(horizontal='center', vertical='center', wrap_text=True)
L = Alignment(horizontal='left', vertical='center', wrap_text=True)
S = Alignment(horizontal='left', vertical='center', shrink_to_fit=True)
R = Alignment(horizontal='right', vertical='center')


def f(size=10, bold=False, color=None):
    return Font(name=FONT, size=size, bold=bold, color=color)


def box(ws, rng, text=None, font=None, align=None, fill=None):
    ws.merge_cells(rng)
    first = ws[rng.split(':')[0]]
    if text is not None:
        first.value = text
    first.font = font or f()
    first.alignment = align or L
    for row in ws[rng]:
        for c in row:
            c.border = B
            if fill:
                c.fill = fill


def page_setup(ws, landscape=False, tall=1):
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.orientation = 'landscape' if landscape else 'portrait'
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = tall
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_margins.left = ws.page_margins.right = 0.4
    ws.page_margins.top = ws.page_margins.bottom = 0.5
    ws.print_options.horizontalCentered = True


# ======================================================================
# サロンドロワイヤル ロイヤルカタログ専用申込書
# ======================================================================
ROYAL = [
    ('R1', 'バラエティナッツチョコレート', '90g/袋', '205'),
    ('R2', 'ラ・ラ・ラバナナピーカンナッツチョコレート', '160g(10袋)/箱', '208'),
    ('R3', 'ストーンピーカンナッツチョコレート', '100g/袋', '206'),
    ('R4', '紅茶ピーカンナッツチョコレート', '100g/袋', '207'),
    ('R5', 'キャンディコートピーカンナッツチョコレート', '100g/袋', '122'),
    ('R6', 'ココア掛けピーカンナッツチョコレート', '100g/袋', '123'),
    ('R7', '抹茶ピーカンナッツチョコレート', '100g/袋', '124'),
    ('R8', 'ストロベリーピーカンナッツチョコレート', '100g/袋', '127'),
    ('R9', '黒胡麻ピーカンナッツチョコレート', '100g/袋', '125'),
    ('R10', '塩ピーカンナッツチョコレート', '100g/袋', '126'),
    ('R11', 'ラ・ラ・ラピーカン10', '160g(10袋)/箱', '159'),
    ('R12', 'ラ・ラ・ラココアがけピーカン', '160g(10袋)/箱', '161'),
    ('R13', 'ラ・ラ・ラ抹茶ピーカン', '160g(10袋)/箱', '160'),
    ('R14', 'ラ・ラ・ラ塩ピーカン', '160g(10袋)/箱', '164'),
    ('R15', 'ラ・ラ・ラストロベリーピーカン', '160g(10袋)/箱', '165'),
    ('R16', 'ラ・ラ・ラほうじ茶ミルクピーカンチョコレート', '160g(10袋)/箱', '8707'),
    ('R17', 'ラ・ラ・ラピーカン20', '320g(20袋)/箱【紙袋】', '194'),
    ('R18', 'ピーカンアソート3種箱', '480g(30袋)/箱【紙袋】', '196'),
    ('R19', 'ピーカンアソート4種箱', '640g(40袋)/箱【紙袋】', '197'),
    ('R20', 'ココアミルクチョコレート', '170g/袋', '82'),
    ('R21', '抹茶ボールチョコレート', '170g/袋', '193'),
    ('R22', 'いちごボールチョコレート', '170g/袋', '24'),
    ('R23', 'コーヒーチョコレート', '170g/袋', '61'),
    ('R24', '紅茶チョコレート', '170g/袋', '54'),
    ('R25', 'マスカルポーネボールチョコレート', '170g/袋', '603'),
    ('R26', 'ストロベリーチョコレート', '130g/袋', '71'),
    ('R27', 'プチレーズンチョコレート', '220g/袋', '368'),
    ('R28', 'いちじくミルクチョコレート', '100g/袋', '35'),
    ('R29', 'オーロラアーモンドチョコレート', '150g/袋', '162'),
    ('R30', 'ピスタチオミルクチョコレート', '100g/袋', '36'),
    ('R31', 'ティラミスアーモンドチョコレート', '150g/袋', '26'),
    ('R32', '黒胡麻アーモンドチョコレート', '150g/袋', '621'),
    ('R33', '塩アーモンドチョコレート', '150g/袋', '144'),
    ('R34', 'ホワイトココアアーモンドチョコレート', '150g/袋', '84'),
    ('R35', 'マカデミアンナッツチョコレート', '115g/袋', '46'),
    ('R36', 'ココアコートアーモンドチョコレート', '150g/袋', '85'),
    ('R37', 'ミックスアーモンドチョコレート', '150g/袋', '37'),
    ('R38', '楽しみま専科(小)', '170g/袋', '137'),
    ('R39', '楽しみま専科(大)', '350g/袋', '138'),
    ('R40', 'ゴールデンピーカンナッツ 90g', '90g/袋', '55'),
    ('R41', 'ゴールデンピーカンナッツ 270g', '270g/袋', '5501'),
    ('R42', 'スタンドパックプルーン', '450g/チャック式袋', '89'),
    ('R43', 'あられチョコレート', '160g/袋', '268'),
    ('R44', 'ピリ辛あられチョコミルク', '160g/袋', '538'),
    ('R45', 'ピーカンナッツカラカラ', '120g/袋', '199'),
    ('R46', 'ハイカカオチョコレート', '170g/袋', '107'),
    ('R47', 'チョコレートギフト', '35個/缶', '39'),
    ('R48', 'ガイドドッグココアミルクチョコレート', '150g/箱', '192'),
    ('R49', 'ピュアートショコラ', '24枚/箱', '260'),
    ('R50', 'リッチピーカンクッキーチョコ掛け 8枚入', '8枚入/箱【紙袋】', '212'),
    ('R51', 'リッチピーカンクッキーチョコ掛け 12枚入', '12枚入/箱【紙袋】', '213'),
    ('R52', 'エクセレントチョコギフトセット 4箱', '4箱セット/箱【紙袋】', '202'),
    ('R53', 'エクセレントチョコギフトセット 6箱', '6箱セット/箱【紙袋】', '203'),
    ('R54', 'クィーンズギフト', '6種/箱【紙袋】', '279'),
    ('R55', 'サクッとショコラのカルテット', '3袋×4種/箱【紙袋】', '93'),
    ('', '平袋', '32×18×マチ4cm（有料@10円）', '14'),
    ('', '紙袋(中)', '27×27×マチ10cm（有料@30円）', '308'),
    ('', '紙袋(大)', '32×40×マチ11cm（有料@40円）', '9'),
    ('', 'ロイヤルコレクションカタログ', '', '318'),
]


def make_royal(path):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = 'ロイヤルカタログ申込書'
    # 列: A No / B 商品名 / C 内容量 / D コード / E 数量 / F 余白 / G No / H 商品名 / I 内容量 / J コード / K 数量
    widths = [5, 36, 22, 7, 7, 1.5, 5, 36, 22, 7, 7]
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w

    ws.merge_cells('A1:K1')
    ws['A1'] = 'ロイヤルカタログ専用申込書（2026-27年）'
    ws['A1'].font = f(16, True)
    ws['A1'].alignment = C
    ws.row_dimensions[1].height = 28
    ws.merge_cells('A2:K2')
    ws['A2'] = ('取り扱い期間 2026年10月1日（木）～2027年9月30日（木）　'
                '／　FAX 0120-5-68586（サロンドロワイヤル）')
    ws['A2'].font = f(9)
    ws['A2'].alignment = C

    # 送り主（請求先）
    box(ws, 'A3:B3', '送り主（請求先）　お名前', f(9, True), fill=HEAD_FILL)
    box(ws, 'C3:E3', '', f())
    box(ws, 'G3:H3', 'ご担当者', f(9, True), fill=HEAD_FILL)
    box(ws, 'I3:K3', '', f())
    box(ws, 'A4:B4', '電話番号', f(9, True), fill=HEAD_FILL)
    box(ws, 'C4:E4', '', f())
    box(ws, 'G4:H4', '□ 新規の場合はチェック', f(9), fill=HEAD_FILL)
    box(ws, 'I4:K4', '', f())
    box(ws, 'A5:B5', 'ご住所 〒', f(9, True), fill=HEAD_FILL)
    box(ws, 'C5:K5', '', f())
    box(ws, 'A6:B6', 'お届け先（請求先と違う場合のみ）', f(9, True), fill=HEAD_FILL)
    box(ws, 'C6:K6', 'お名前：　　　　　　　電話：　　　　　　　ご住所 〒', f(9))
    for r in range(3, 7):
        ws.row_dimensions[r].height = 22

    HEAD = 8
    half = 30
    cols_sets = [(1, ROYAL[:half]), (7, ROYAL[half:])]
    for c0, items in cols_sets:
        for j, h in enumerate(['No.', '商品名', '内容量', 'コード', '数量']):
            cell = ws.cell(row=HEAD, column=c0 + j, value=h)
            cell.font = f(10, True)
            cell.alignment = C
            cell.border = B
            cell.fill = HEAD_FILL
        for k, (no, name, spec, code) in enumerate(items):
            r = HEAD + 1 + k
            vals = [no, name, spec, code, None]
            for j, v in enumerate(vals):
                cell = ws.cell(row=r, column=c0 + j, value=v)
                cell.border = B
                cell.font = f(9 if j != 1 else 10)
                cell.alignment = [C, S, S, C, C][j]
                if j == 4:
                    cell.fill = QTY_FILL
                    cell.font = f(11, True)
        # 空き行を枠だけ埋める
        last_item_row = HEAD + len(items)
        for r in range(last_item_row + 1, HEAD + half + 1):
            for j in range(5):
                ws.cell(row=r, column=c0 + j).border = B
        sub = HEAD + half + 1
        ws.cell(row=sub, column=c0).border = B
        ws.cell(row=sub, column=c0).fill = HEAD_FILL
        box(ws, f'{get_column_letter(c0 + 1)}{sub}:{get_column_letter(c0 + 3)}{sub}',
            '小計', f(10, True), C, HEAD_FILL)
        q = get_column_letter(c0 + 4)
        cell = ws[f'{q}{sub}']
        cell.value = f'=SUM({q}{HEAD + 1}:{q}{HEAD + half})'
        cell.font = f(11, True)
        cell.alignment = C
        cell.border = B

    for r in range(HEAD + 1, HEAD + half + 1):
        ws.row_dimensions[r].height = 21
    ws.row_dimensions[HEAD].height = 20

    tot = HEAD + half + 2
    ws[f'G{tot}'].border = B
    ws[f'G{tot}'].fill = HEAD_FILL
    box(ws, f'H{tot}:J{tot}', '合計数量', f(11, True), C, HEAD_FILL)
    ws[f'K{tot}'] = f'=E{HEAD + half + 1}+K{HEAD + half + 1}'
    ws[f'K{tot}'].font = f(12, True)
    ws[f'K{tot}'].alignment = C
    ws[f'K{tot}'].border = B

    n = tot + 2
    box(ws, f'A{n}:B{n}', 'お届け方法・ご指定日', f(9, True), fill=HEAD_FILL)
    box(ws, f'C{n}:K{n}', '□ 特になし　　□ 指定（　　月　　日）　□ まで　□ のみ'
        '　※どちらにもチェックがない場合は、記載の日を指定させていただきます。', f(9), S)
    box(ws, f'A{n + 1}:B{n + 1}', '時間指定', f(9, True), fill=HEAD_FILL)
    box(ws, f'C{n + 1}:K{n + 1}', '□ 午前中　□ 14時～16時　□ 16時～18時　□ 18時～20時　□ 19時～21時', f(9))
    box(ws, f'A{n + 2}:B{n + 2}', '返信先FAX番号', f(9, True), fill=HEAD_FILL)
    box(ws, f'C{n + 2}:K{n + 2}', '（REFAX希望の場合）', f(9))
    for r in (n, n + 1, n + 2):
        ws.row_dimensions[r].height = 22
    ws.merge_cells(f'A{n + 3}:K{n + 4}')
    ws[f'A{n + 3}'] = ('※ R17・18・19・50・51・52・53・54・55には【紙袋】が付いています（別途紙袋の注文は不要）。'
                       '注文済みの分に追加・変更はできません。最終注文数をよく確認のうえご注文ください。')
    ws[f'A{n + 3}'].font = f(8)
    ws[f'A{n + 3}'].alignment = L
    ws.row_dimensions[n + 3].height = 18
    ws.row_dimensions[n + 4].height = 18

    page_setup(ws, landscape=False)
    ws.print_area = f'A1:K{n + 4}'
    wb.save(path)


# ======================================================================
# ナイスユニ（九州味市場）注文書
# ======================================================================
X = '包装不可'
NICE = [
    (2, '7010', '九州ラーメン 長浜ラーメン 3食', 1300, 756, ''),
    (2, '7012', '九州ラーメン 博多だるまラーメン 3食', 2000, 1404, ''),
    (2, '7016', '九州ラーメン 博多一双 4食', 2100, 1458, ''),
    (2, '7024', '一風堂 赤丸白丸 乾麺 4食入り', 2000, 1296, ''),
    (2, '7020', '九州ラーメン 博多の行列ができる名店セット1 3食', 2200, 1512, ''),
    (2, '7030', 'もつ鍋 楽天地 しょうゆ味 2人前', 2600, 1836, ''),
    (2, '7040', 'ごぼ天うどん 2食', 1200, 680, ''),
    (3, '6010', '宮崎名物 鶏炭火焼き 塩胡椒味 3パック入', 2300, 1620, ''),
    (3, '6030', 'おうちdeレストラン 牛タンシチュー 3パック入り', 2800, 1944, ''),
    (3, '6020', '九州おつまみ 国産九州牛肉炭火焼き 3パック入り', 2500, 1728, ''),
    (3, '6040', '焼肉アリラン飯店の牛タン塩 3パック入り', 2800, 1944, ''),
    (3, '6042', '焼肉アリラン飯店の牛ホルモン塩 3パック入り', 2800, 1944, ''),
    (4, '31320', '大きく使って小さく収納レジバッグ(オレンジ)', 1100, 550, X),
    (4, '9020', '勝利をつかめ！デザイナーズタオル', 1100, 660, X),
    (4, '35950', 'アウトドアに便利な多機能マルチハサミ', 1100, 550, X),
    (4, '34847', '万能クッカー アウトドアメスティン', 2000, 1320, X),
    (4, '34846', 'ステンレスアウトドアクッカーセット', 1100, 715, X),
    (5, '3010', 'まぜご飯の素 ふぐめし(3袋入り)', 2700, 1782, ''),
    (5, '3012', 'まぜご飯の素 あなごめし(3袋入り)', 2900, 1944, ''),
    (5, '3014', 'まぜご飯の素 さけめし(3袋入り)', 2900, 1944, ''),
    (5, '3016', 'まぜご飯の素 かにめし(3袋入り)', 2900, 2106, ''),
    (5, '3018', 'まぜご飯の素 しじみめし(3袋入り)', 2500, 1674, ''),
    (6, '3022', 'まぜご飯の素 高級のどぐろ(3袋入り)', 3400, 2268, ''),
    (6, '3024', 'まぜご飯の素 あさりめし(3袋入り)', 2500, 1728, ''),
    (6, '4010', 'さざえめしの素(炊き込み)', 1800, 1188, ''),
    (6, '4012', 'ふぐめしの素(炊き込み)', 1800, 1188, ''),
    (7, 'E13401', 'あまおう苺バウムクーヘン&プチフィナンシェ ギフトボックス', 1500, 1026, ''),
    (7, 'E13301', 'グランドパーク小樽監修 スイートセレクション', 1500, 1026, ''),
    (7, 'E18701', '美味之誉 詰合せ', 1500, 1026, ''),
    (7, 'E16201', '有明のり・永谷園松茸風味お吸い物詰合せ', 1100, 756, ''),
    (7, 'E13101', 'スイートバスケット ブラウニー詰合せ', 1500, 1026, ''),
    (7, 'E13901', 'ガトー・クロンヌ スイーツギフト', 1500, 1026, ''),
    (8, 'E15102', 'かりんとう詰合せ', 2500, 1512, ''),
    (8, 'E15302', '天然水おかき まろやかさん', 2500, 1512, ''),
    (8, 'E14702', '風雅甘々 和菓子詰合せ', 2500, 1512, ''),
    (8, 'E15202', '華優雅 えびせんギフト', 2500, 1512, ''),
    (8, 'E14801', 'あられ・羊かん詰合せ', 2500, 1512, ''),
    (8, 'E15402', 'いろどり野菜おかき', 2500, 1512, ''),
    (9, 'E13501', 'ドトールコーヒー&スイーツバラエティ', 2500, 1512, ''),
    (9, 'E14603', '宇治抹茶香るオーレとゴーフレット', 3000, 1890, ''),
    (9, 'E14105', '堂島珈琲&ふんわりブッセと焼菓子セット', 2500, 1512, ''),
    (9, 'E14102', '神戸浪漫パイ&クッキーセット', 2500, 1512, ''),
    (9, 'E13702', 'ミル・ガトー スイーツセレクト', 2500, 1512, ''),
    (9, 'E14002', '神戸の珈琲の匠&クッキーセット', 2500, 1512, ''),
    (10, 'E17502', '味の蔵 食卓詰合せ', 3000, 1890, ''),
    (10, 'E19004', '坂井宏行監修 C\'est bon cadeau ～素敵な贈り物～', 2500, 1512, ''),
    (10, 'E19402', '福匠庵 匠の一膳 フリーズドライスープ詰合せ', 2500, 1512, ''),
    (10, 'E19502', 'フリーズドライ「お味噌汁・スープ詰合せ」', 2500, 1512, ''),
    (10, 'E17101', '雅和膳 詰合せ', 2500, 1512, ''),
    (10, 'E19303', 'タニタ食堂監修減塩みそ汁・白子のり詰合せ', 3000, 1890, ''),
    (11, 'E20801', '初代田蔵 新潟県産こしひかりギフト', 3500, 2160, ''),
    (11, 'E20401', '信州そば・讃岐うどん詰合せ', 1800, 1080, ''),
    (11, 'E20003', '島原手延そうめん', 2500, 1512, ''),
    (11, 'E20602', '福山製麺所「旨麺」', 2500, 1512, ''),
    (11, 'E20502', '彩食ファクトリー 味わいソースで食べるパスタセット', 2500, 1512, ''),
    (11, 'E20703', '味わいビーフカレー', 2500, 1512, ''),
    (11, 'E20201', '揖保乃糸・つゆ付き', 3000, 1890, ''),
    (12, 'E04301', '今治タオルブランド 千鳥格子 タオルセット', 2500, 1540, ''),
    (12, 'E02502', 'FILA ロングタオル', 1800, 1100, ''),
    (12, 'E06201', '今治 ワッフルソフト タオルセット', 2500, 1540, ''),
    (12, 'E10003', '一越金彩ソフト金封ふくさ慶弔セット', 2500, 1540, ''),
    (12, 'E12803', '湯シリーズ 薬用入浴剤 湯ギフト', 3000, 1925, ''),
    (12, 'E11004', 'マリ・クレール 電子レンジ容器4Pc', 1800, 1100, ''),
    (12, 'E10801', '粋 真空Wステンタンブラー(320ml)ペアセット', 3500, 2200, ''),
    (13, '52679', 'アクエリアスパウダー 5袋パック×6箱入り', 5500, 3780, X),
    (13, '53043', 'ミニッツQooみかん125パウチ 6個入り×5箱入り', 10000, 7560, X),
    (13, '53044', 'ミニッツQooぶどう125パウチ 6個入り×5箱入り', 10000, 7560, X),
    (13, '53045', 'ミニッツQooりんご125パウチ 6個入り×5箱入り', 10000, 7560, X),
    (13, '53046', 'ミニッツメイド朝バナナ180パウチ 6個入り×4箱入り', 9000, 6480, X),
    (13, '53048', 'ミニッツメイド朝マンゴ180パウチ 6個入り×4箱入り', 9000, 6480, X),
]


def make_nice(path):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = '九州味市場注文書'
    # 列: A ページ / B 商品名 / C 商品コード / D 上代 / E 納価 / F 数量 / G 簡易包装数量 / H 金額
    widths = [6, 54, 10, 9, 9, 8, 10, 12]
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w

    ws.merge_cells('A1:H1')
    ws['A1'] = '九州味市場　注文書（カタログNo. 2026 vol.1-3）'
    ws['A1'].font = f(16, True)
    ws['A1'].alignment = C
    ws.row_dimensions[1].height = 28
    ws.merge_cells('A2:H2')
    ws['A2'] = '注文（FAX送信）日：　　　　年　　月　　日'
    ws['A2'].font = f(10)
    ws['A2'].alignment = Alignment(horizontal='right', vertical='center')

    info = [
        ('団体名（よみがな）', ''),
        ('ご注文主 ご住所 〒', '※チームで物品販売をお取りまとめ（お支払）される方をご記入ください'),
        ('ご担当者名（かな）', ''),
        ('ご連絡先 TEL／携帯', 'TEL：　　　　　　　　　携帯：'),
        ('メールアドレス【必須】', '※納期調整・発送連絡に必要です'),
        ('サブ担当者（代表者様の親族以外）【必須】', '氏名：　　　　　　　　　電話番号：'),
        ('お届け先 ご住所 〒', '※注文主と異なる場合のみ'),
        ('お届け先 ご氏名／TEL', '氏名：　　　　　　　　　TEL：'),
        ('配送時間指定', '□なし　□午前中　□12～14時　□14～16時　□16～18時　□18～20時'),
        ('支払い方法', '□銀行振込　□コンビニ振込　（※お支払いは商品到着から2週間以内）'),
    ]
    r = 3
    for label, val in info:
        ws.merge_cells(f'A{r}:B{r}')
        ws[f'A{r}'] = label
        ws[f'A{r}'].font = f(9, True)
        ws[f'A{r}'].fill = HEAD_FILL
        ws[f'A{r}'].alignment = L
        for c in ('A', 'B'):
            ws[f'{c}{r}'].border = B
        box(ws, f'C{r}:H{r}', val, f(9, color='808080' if val.startswith('※') else None))
        ws.row_dimensions[r].height = 22
        r += 1
    # ラベル列は A:B 結合だと商品名列が広すぎるので、表示は問題なし（A6+B48）

    HEAD = r + 1  # 1行空ける
    heads = ['ｶﾀﾛｸﾞ\nﾍﾟｰｼﾞ', '商品名', '商品コード', '上代\n(税込)', '納価\n(税込)', '数量', '簡易包装\n数量', '金額\n(納価×数量)']
    for j, h in enumerate(heads, 1):
        cell = ws.cell(row=HEAD, column=j, value=h)
        cell.font = f(9, True)
        cell.alignment = C
        cell.border = B
        cell.fill = HEAD_FILL
    ws.row_dimensions[HEAD].height = 30

    prev_page = None
    for k, (page, code, name, jodai, noka, pack) in enumerate(NICE):
        rr = HEAD + 1 + k
        vals = [page, name, code, jodai, noka, None, pack or None, f'=IF(F{rr}="","",E{rr}*F{rr})']
        for j, v in enumerate(vals, 1):
            cell = ws.cell(row=rr, column=j, value=v)
            top = thick if (prev_page is not None and page != prev_page) else thin
            cell.border = Border(left=thin, right=thin, top=top, bottom=thin)
            cell.font = f(9 if j != 2 else 10)
            cell.alignment = [C, S, C, R, R, C, C, R][j - 1]
            if j in (4, 5, 8):
                cell.number_format = '#,##0'
            if j == 6:
                cell.fill = QTY_FILL
                cell.font = f(11, True)
            if j == 7 and pack:
                cell.font = f(8, color='C00000')
        ws.row_dimensions[rr].height = 19
        prev_page = page

    last = HEAD + len(NICE)
    tot = last + 1
    for rr_ in (tot, tot + 1):
        ws[f'A{rr_}'].border = B
        ws[f'A{rr_}'].fill = HEAD_FILL
    box(ws, f'B{tot}:E{tot}', '合計数量', f(11, True), C, HEAD_FILL)
    ws[f'F{tot}'] = f'=SUM(F{HEAD + 1}:F{last})'
    ws[f'G{tot}'] = f'=SUM(G{HEAD + 1}:G{last})'
    ws[f'H{tot}'] = '個'
    for c in 'FGH':
        ws[f'{c}{tot}'].font = f(11, True)
        ws[f'{c}{tot}'].alignment = C
        ws[f'{c}{tot}'].border = B
    tot2 = tot + 1
    box(ws, f'B{tot2}:G{tot2}', '合計金額【納価・税込】　▼54,000円未満は別途送料追加です', f(11, True, 'C00000'), C, HEAD_FILL)
    ws[f'H{tot2}'] = f'=SUM(H{HEAD + 1}:H{last})'
    ws[f'H{tot2}'].number_format = '#,##0"円"'
    ws[f'H{tot2}'].font = f(11, True)
    ws[f'H{tot2}'].alignment = R
    ws[f'H{tot2}'].border = B
    ws.row_dimensions[tot].height = 24
    ws.row_dimensions[tot2].height = 24
    ws.merge_cells(f'A{tot2 + 1}:H{tot2 + 1}')
    ws[f'A{tot2 + 1}'] = '★送料無料エリア外、離島お届け先の場合、送料追加で合計金額は変わります。「包装不可」の商品は簡易包装できません。'
    ws[f'A{tot2 + 1}'].font = f(8, color='C00000')

    ws.print_title_rows = f'{HEAD}:{HEAD}'
    page_setup(ws, landscape=False, tall=2)
    ws.print_area = f'A1:H{tot2 + 1}'
    wb.save(path)


make_royal(OUT + '/サロンドロワイヤル_ロイヤルカタログ申込書.xlsx')
make_nice(OUT + '/ナイスユニ_九州味市場注文書.xlsx')
print('ok')
