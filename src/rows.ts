/**
 * 科目マスタ（実在の科目だけ）から、表の行を組む。小計・率・見出し・空行はビジュアルが作る。
 *
 * - 名前に意味を持たせない。区分の名前から型（売上高・流動資産…）を
 *   当てることはしない。区分の並びは区分マスタの区分の並び、無ければ科目の並び（区分の最初の科目）
 * - 科目の段は何段でもよい（科目の欄に入れた列。科目名より上の段が groups）。一番上の段が区分、その下の段は段ごとの小計（中分類…）。
 *   科目名だけ（groups が空）なら、科目ごとに区分になる。科目が 1 つで段と同じ名前なら、小計を付けずにその行を段の行にする
 * - 向き（貸方フラグ）は任意。向きの分からない区分は、届いた値のまま足して色を付けない（止めない）
 * - 計算行：段階利益・合計・比率は、すべて書式ペインの「計算行」で足す。小計はどこからの区分から置く場所の区分まで、
 *   比率は分子の行 ÷ 分母の行
 * - 指標の行：指標の欄のメジャーを、書式ペインのメジャーごとの置く場所に置く。行の後ろ（人数・時間・EBITDA
 *   のような会社独自の行。届いた値のまま、集計・書式・良し悪しはメジャーごとの設定）か、行の「うち」（親の行と同じ見せ方）。
 *   科目の表の「内訳の親」と「書式」の欄はやめた（ファクトが足せない形と、ディメンションに見せ方を持たせる形になるため）。
 *   行の後ろに置いた指標は、その下に「行」の階層（区分 → 中分類 → 行）でその指標の値を出せる（書式ペインの「行の階層」。値のある節だけ、
 *   値は Power BI が段ごとに計算したまま）
 * - 科目の性質は 2 つのフラグ：貸方フラグ（正常な残高が貸方）と残高フラグ（期末を取る）。
 *   空の貸方フラグは区分の向きを継ぎ、空の残高フラグはフロー。収益・費用・資産…の分類は持たない
 * - 符号：データは借方プラスにそろえてから受け取る（signs.ts）。区分は自分の向きでプラスに見せる。区分の向きは区分の中の科目の
 *   貸方フラグの金額の多数（科目の数ではなく。値引の科目が多くても売上の向き）。向きの逆の科目（評価勘定：減価償却累計額・
 *   貸倒引当金・自己株式・売上値引）は ▲ で見せる（行を足すと小計になる）。小計の行は足す範囲の最初の区分の向き
 * - 良し悪し：貸方のフローは増えると良い、借方のフローは増えると悪い、残高は中立。評価勘定は区分の良し悪しのまま
 * - 比率の行は、分子と分母の行を期間で集計してから割る
 * - 並び：区分の中は科目の並び → コード。小計を科目の上か下に置くかは表全体で選ぶ。うちは親の行の下
 */
import { maxOf, minOf } from "./shared/minMax";
import { compareJa } from "./collate";
import { AccountRecord, INDICATOR_KEY, TOTAL_ACCOUNT, indicatorOfLevel, isIndicatorLevel } from "./data";
import { Expr, FormulaError, parseFormula } from "./formula";
import { AMOUNT_FORMAT, RowFormat, parseRowFormat } from "./numberFormat";

/** others は見る人が選ばなかった科目をまとめた「その他」の行（picks.ts） */
export type RowType = "detail" | "subtotal" | "step" | "calc" | "measure" | "breakdown" | "others" | "blank" | "heading";
export type Aggregation = "flow" | "stock" | "calc";
/** 1 = 増えて良い、-1 = 増えて悪い、0 = 色を付けない */
export type GoodDirection = 1 | -1 | 0;
export type ParentPosition = "below" | "above";

/** 足す行と重み（借方プラスのデータの値を足すときの係数） */
export interface Summand {
    code: string;
    weight: number;
}

export interface RowDef {
    code: string;
    name: string;
    type: RowType;
    /** 表示の値 = 足した値（借方プラス）× sign。貸方の向きの行は −1 */
    sign: 1 | -1;
    good: GoodDirection;
    aggregation: Aggregation;
    format: RowFormat;
    /** 率の行の式（[分子] / [分母]） */
    formula: Expr | null;
    /** 式が引く行のコード */
    refs: string[];
    /** 割り算の行で、分母が 0 以下の期間は空にする（計算行の「0 以下のとき」。既定は割る） */
    positiveDenominator?: boolean;
    /** 割り算の行で、分子が 0 以下の期間も空にする（計算行の「分子か分母が 0 以下なら空」） */
    positiveNumerator?: boolean;
    /** 子（表示の並び順）。囲みの帯はここから引く */
    children: string[];
    /** 小計・段階の行で足す行 */
    summands: Summand[];
    /** 指標の行（と行の階層の行）で、片側だけ空の月を 0 とみなして差を出すか（表に出す指標はいつも。表に出さない指標は計算行の分子・分母にだけ使うので付けない。compute.ts の basisMonths） */
    blankZero?: boolean;
    /** 段階の行のうち、後の段階の行が足す範囲に自分の範囲を含むもの（売上総利益 → 営業利益 → …の途中）。線は二重線でなく小計の線 */
    continued?: boolean;
}

export interface DisplayRow {
    def: RowDef;
    /** 木の深さ。一番上の段が 0 */
    depth: number;
}

/** 科目の性質（2 つのフラグ。空の貸方フラグは区分の向き、空の残高フラグはフロー）。符号の持ち方をそろえるのに使う（signs.ts） */
export interface AccountTraits {
    /** 正常な残高が貸方か。分からなければ null */
    credit: boolean | null;
    /** 残高（期末を取る）か */
    stock: boolean;
    /** 金額の科目か：足さない区分でない。符号の持ち方はこの科目だけに効く */
    amount: boolean;
    /** 区分の合計に足す科目か（区分と残高かフローかの違う科目・うちは足さない）。符号の持ち方の見分けはこの科目だけで見る */
    inTotal: boolean;
}

/** 書式ペインの選択肢。value は保存する値 */
export interface CalcChoices {
    /** 計算行の置く場所・どこからの区分（表の並び） */
    sections: Array<{ value: string; displayName: string }>;
    /**
     * 比率の分子・分母に使える行（区分は「§sec:区分」、書式ペインの小計は「§calc:本目」、指標は「§ind:queryName」、ほかは行のコード。
     * 比率の行は入れない）
     */
    refs: Array<{ value: string; displayName: string }>;
    /** 指標の置く場所（表の行。見出しの区分も「§sec:区分」。空行は入れない） */
    places: Array<{ value: string; displayName: string }>;
}

/** 「その他」の行のコード（親の行のコードに付ける。picks.ts）。指標の置く場所「その他の後ろ」も同じ値（OTHERS_KEY + 親の行のコード） */
export const OTHERS_KEY = "§others:";

export interface RowModel {
    rows: Map<string, RowDef>;
    display: DisplayRow[];
    warnings: string[];
    /** 科目のコード → 性質（金額の行のうちも入れる） */
    traits: Map<string, AccountTraits>;
    calcChoices: CalcChoices;
    /** 行のうち（親の行のコード → うちの行のコード）。合計行・計算行の小計のうちは子（children）に入らないので、折りたたみはここも見る */
    attached: Map<string, string[]>;
    /** 行の後ろに置いた指標（置く場所の行のコード → 指標の行のコード）。折りたたみで、子の後ろに置いた指標も一緒に隠す */
    following: Map<string, string[]>;
    /**
     * 「その他の後ろ」に置いた指標（親の行のコード → 指標の行のコード）。見る人が科目を選ぶ前は親の最後の子の後ろに置き（following は最後の子）、
     * 選んで「その他」ができたら picks.ts がその他の後ろへ移す
     */
    othersAfter?: Map<string, string[]>;
    /** 科目のコード → 区分（一番上の段の名前。科目名だけの表は科目ごとの区分の名前） */
    sectionOf: Map<string, string>;
}

/** 書式ペインで足す計算行（「計算行」カードの編集する行）。小計はどこからの区分から置く場所の区分までの合計、比率は分子の行 ÷ 分母の行 */
export interface CalcRowSpec {
    /** 書式ペインの何本目か（1 から。警告に出す） */
    slot: number;
    kind: "subtotal" | "ratio";
    name: string;
    /** 小計の足し始めの区分。null は表の最初 */
    from: string | null;
    /** この区分の後に置く（小計はここまで足す）。null は表の最後 */
    after: string | null;
    /**
     * 開始・終了の区分を選んだときの、表の区分の並び（sectionChoiceValue）。区分が表に無いとき（外のフィルターで区分の科目が全部
     * 値なしになり、区分ごと消えたとき）に、この並びで範囲を決める。科目の並びの値は届いた科目だけで振り直される（data.ts の
     * assignOrder）ので、区分が消えると位置がずれて使えない。名前だけの古い保存値は null（区分が無ければ出さない）
     */
    fromSequence?: string[] | null;
    afterSequence?: string[] | null;
    /**
     * 挿入位置（書式ペインの「挿入位置」）。無ければ after の区分の後ろ（小計は終了位置の後ろ）。target は CalcChoices.places の value
     * （区分は「§sec:区分」）で、null は表の最後（atStart なら表の最初）。sequence は区分を選んだときの区分の並び（区分が消えたら前に出ている区分）
     */
    place?: { target: string | null; atStart: boolean; sequence: string[] | null };
    /** 比率の分子・分母の行（CalcChoices.refs の value） */
    numerator: string | null;
    denominator: string | null;
    /** 比率の書式。空なら 0.0% */
    format: string | null;
    /** 比率の分母が 0 以下の期間は空にする（既定は割る。両方マイナスでプラスの率が出る） */
    positiveDenominator?: boolean;
    /** 比率の分子が 0 以下の期間も空にする（Excel の帳票の IF(OR(分子<=0, 分母<=0), --, ...)） */
    positiveNumerator?: boolean;
    /** 比率の良し悪し（小計は足す範囲の最初の区分の向き） */
    good: GoodDirection;
}

/** 指標の行。書式ペインの「指標」カードのメジャーごとの設定から作る（viewModel） */
export interface IndicatorSpec {
    /** 行のコード（INDICATOR_KEY + queryName） */
    code: string;
    name: string;
    /** 置く場所の行（CalcChoices.places の value）。null は表の最後（atStart なら表の最初） */
    target: string | null;
    /** 表の最初に置く（target は null）。左右分割で、指標の表を左に置く */
    atStart?: boolean;
    /** after：置く場所の行（とその下の行）の後ろ。under：置く場所の行の「うち」（親の行と同じ見せ方で、集計・書式・良し悪しも親に合わせる） */
    /** after：行の後ろ。under：行のうち。hidden：表に出さず、計算行の分子・分母にだけ使う */
    mode: "after" | "under" | "hidden";
    /** 後ろに置くときの期間の集計（合計・期末） */
    aggregation: "flow" | "stock";
    /** 後ろに置くときの書式（空は金額） */
    format: RowFormat;
    good: GoodDirection;
    /** 行の後ろに置いた指標の下に出す「行」の階層の節（値のある節だけ）。無ければ出さない */
    levels?: IndicatorLevel[];
    /** 片側だけ空の月を 0 とみなして差を出す（viewModel が表に出す指標に付ける。値の行と同じ） */
    blankZero?: boolean;
}

/** 指標の行の下に出す「行」の階層の節（data.ts の IndicatorNode に、行のコードと並びを添えたもの） */
export interface IndicatorLevel {
    /** 行のコード（data.ts の indicatorLevelCode） */
    code: string;
    /** 上の段からの値（空の段は null）。行は最後が行の名前 */
    trail: Array<string | null>;
    /** 行（行の葉）なら科目のキー。区分・中分類は null */
    account: string | null;
    /** 並び（小さいほど先）。行は表の行の並び、表に無い行と区分・中分類は届いた順。区分・中分類は中の行の一番小さい並び */
    order: number;
}

/** 分子・分母・置く場所の行のキーで、区分の行を指すもの（区分の科目が 1 つだと行のコードが科目のコードになるので、区分の名前で持つ） */
export const SECTION_KEY = "§sec:";
/** 書式ペインで足した行のコード（何本目か）。名前から作ると、同じ名前の小計とぶつかって付け替わる */
export const CALC_KEY = "§calc:";
/** 計算行の開始・終了の保存値で、区分の名前の後ろに表の区分の並び（JSON の配列）を添える印 */
const SECTION_SEQUENCE_MARK = "§seq:";
/** 計算行の開始・終了の選択肢の値：区分の名前と、表の区分の並び */
export const sectionChoiceValue = (label: string, sequence: string[]): string => `${label}${SECTION_SEQUENCE_MARK}${JSON.stringify(sequence)}`;
/** 計算行の開始・終了の保存値を、区分の名前と区分の並びに分ける。名前だけの値（前の版の保存）は並びが null */
export function parseSectionChoice(value: string): { label: string; sequence: string[] | null } {
    const at = value.indexOf(SECTION_SEQUENCE_MARK);
    if (at < 0) return { label: value, sequence: null };
    try {
        const sequence: unknown = JSON.parse(value.slice(at + SECTION_SEQUENCE_MARK.length));
        if (Array.isArray(sequence) && sequence.every((v) => typeof v === "string")) return { label: value.slice(0, at), sequence };
    } catch {
        // 読めない並びは名前だけとして扱う
    }
    return { label: value.slice(0, at), sequence: null };
}

export interface BuildOptions {
    position: ParentPosition;
    /** 書式ペインで足す計算行 */
    calcRows?: CalcRowSpec[];
    /** 指標の行（指標の欄の並び） */
    indicators?: IndicatorSpec[];
    /** 区分マスタの区分の並びの列を入れたか。入れたら、並びの空の区分を知らせる。無ければ値で見る */
    sectionMaster?: boolean;
    /** 貸方フラグ・残高フラグの列を入れたか。無ければ値で見る。列が無ければ知らせる（向きが分からない・残高が分からない） */
    flags?: { credit: boolean; balance: boolean };
    /** 科目の金額の大きさ（すべての月・イベントの絶対値の和）。区分の向きの多数を金額で見る。無ければ科目の数で見る */
    magnitude?: (code: string) => number;
    /** すべての区分を足した「合計」の行（根）を出すか。区分が 2 つ以上のときだけ出す */
    totalRow?: boolean;
    /** 合計行と、科目の欄を入れない表の 1 行（data.ts の TOTAL_ACCOUNT）の名前。空なら「合計」 */
    totalName?: string;
}

const DEFAULT_OPTIONS: BuildOptions = { position: "below" };

/** 全角の数字・記号を半角に（Excel の日本語入力で入る －1・○ など） */
function halfWidth(value: string): string {
    return value.normalize("NFKC").replace(/[−–—ー‐]/g, "-");
}

/** フラグ。ON（1・true・はい・○・✓）は true、OFF（0・false・いいえ・×）は false、空と読めないものは null */
export function parseFlag(value: string | null | undefined): boolean | null {
    if (value === null || value === undefined) return null;
    const v = halfWidth(value).trim().toLowerCase();
    if (v === "") return null;
    if (/^(1|true|yes|y|on|はい|有|あり|○|◯|●|✓|✔|〇)$/.test(v)) return true;
    if (/^(0|false|no|n|off|いいえ|無|なし|×|✕|-)$/.test(v)) return false;
    return null;
}

/** コードの並び（並びが同じか無いとき）。数字どうしは数として比べる */
const compareCode = compareJa;

const PERCENT_FORMAT: RowFormat = parseRowFormat("0.0%").format;

/** 区分（読んだものをまとめたもの） */
interface Section {
    label: string;
    /** 区分の向き：正常な残高が貸方か（科目の貸方フラグの金額の多数）。分からなければ null */
    credit: boolean | null;
    /** 残高の区分か */
    stock: boolean;
    /** 足さない区分（区分なし）。見出しの下に並べるだけ。向きの分からない区分は足す（届いた値のまま） */
    other: boolean;
    /** 区分の科目 */
    accounts: AccountRecord[];
    /** 区分マスタの行（区分の科目から、空でない値を集めたもの） */
    master: AccountRecord["section"];
}

/** 区分の空の科目を置く区分。区分マスタの「その他」などとぶつからない名前 */
export const NO_CATEGORY = "（区分なし）";
/** すべての区分を足した合計行（木の根）のコードと名前 */
export const TOTAL_KEY = "§total";
export const TOTAL_NAME = "合計";

/**
 * 科目名より上の段の値（上から）。data.ts は groups を入れる。無ければ（テストの科目の表）区分 → 中分類から作る
 * （区分は空でも 1 段に数える：区分の欄はあるのに空の科目は「区分なし」）
 */
export function groupsOf(account: AccountRecord): Array<string | null> {
    return account.groups ?? [account.category, ...(account.subCategory !== null ? [account.subCategory] : [])];
}

/** 行の向きの符号：貸方の向きは −1（借方プラスのデータを反転して見せる） */
const signOf = (credit: boolean | null): 1 | -1 => (credit ? -1 : 1);
/** 良し悪し：貸方のフローは +、借方のフローは −、残高は色なし。向きが分からなければ（貸方フラグが無い）、届いた値の差がプラスなら良い（2.0） */
const goodOf = (credit: boolean | null, stock: boolean): GoodDirection => (stock ? 0 : credit === false ? -1 : 1);

/** 値を持つ行か（見出し・空行でない） */
const hasValue = (type: RowType) => type !== "heading" && type !== "blank";

export function buildRows(accounts: Map<string, AccountRecord>, options: Partial<BuildOptions> = {}): RowModel {
    const opts: BuildOptions = { ...DEFAULT_OPTIONS, ...options };
    const warnings: string[] = [];
    const warn = (message: string) => {
        if (!warnings.includes(message)) warnings.push(message);
    };
    const list = (names: string[]) => names.slice(0, 3).join("・") + (names.length > 3 ? " ほか" : "");
    const rows = new Map<string, RowDef>();
    const display: DisplayRow[] = [];
    const traits = new Map<string, AccountTraits>();
    const add = (def: Omit<RowDef, "children" | "summands" | "refs" | "formula"> & Partial<RowDef>): RowDef => {
        const row: RowDef = { children: [], summands: [], refs: [], formula: null, ...def };
        rows.set(row.code, row);
        return row;
    };
    /** 同じコードが既にあれば番号を付ける（見出し・段階の行・率の行の名前がぶつかっても上書きしない） */
    // 取ったコードは、行を足す前でも押さえる（段の小計は、子を組んでから行を足すので、同じ名前の小計が同じコードを取った）
    const taken = new Set<string>();
    const uniqueCode = (base: string) => {
        let code = base;
        for (let n = 2; rows.has(code) || taken.has(code); n++) code = `${base}:${n}`;
        taken.add(code);
        return code;
    };
    const byOrder = (a: AccountRecord, b: AccountRecord) => {
        const oa = a.order ?? Number.POSITIVE_INFINITY;
        const ob = b.order ?? Number.POSITIVE_INFINITY;
        return oa !== ob ? oa - ob : compareCode(a.code, b.code);
    };
    // 科目の欄を入れない表の 1 行は、合計行の名前で出す
    const named = (a: AccountRecord) => (a.code === TOTAL_ACCOUNT && opts.totalName ? { ...a, name: opts.totalName } : a);
    const sorted = Array.from(accounts.values()).map(named).sort(byOrder);
    const flags = opts.flags ?? {
        credit: sorted.some((a) => (a.creditFlag ?? null) !== null),
        balance: sorted.some((a) => (a.balanceFlag ?? null) !== null),
    };

    // ---- 区分に分ける
    const sectionMap = new Map<string, Section>();
    const noCategory: string[] = [];
    /** 科目の、区分より下の段の値（区分の中の小計を組む） */
    const innerGroups = new Map<string, Array<string | null>>();
    /** 科目名だけの表の区分の名前：科目名。同じ名前の科目があればコードを添える */
    const flatNames = new Map<string, number>();
    for (const account of sorted) if (groupsOf(account).length === 0) flatNames.set(account.name, (flatNames.get(account.name) ?? 0) + 1);
    for (const account of sorted) {
        const groups = groupsOf(account);
        const label = groups.length === 0 ? ((flatNames.get(account.name) ?? 0) > 1 ? `${account.name}（${account.code}）` : account.name) : (groups[0] ?? NO_CATEGORY);
        innerGroups.set(account.code, groups.slice(1));
        if (groups.length > 0 && groups[0] === null) noCategory.push(account.name);
        let section = sectionMap.get(label);
        if (!section) {
            section = { label, credit: null, stock: false, other: false, accounts: [], master: { ...account.section } };
            sectionMap.set(label, section);
        }
        // 区分マスタの列は、区分の科目のどれかに入っていればよい
        const master = section.master as unknown as Record<string, unknown>;
        for (const [field, value] of Object.entries(account.section)) if (master[field] === null && value !== null) master[field] = value;
        section.accounts.push(account);
    }
    if (noCategory.length > 0) warn(`区分の空の行がある（${list(noCategory)}）。「${NO_CATEGORY}」として最後に並べた`);

    // 区分の並びの列を入れたか。列の有無が分からないときは値で見る
    const useMaster = opts.sectionMaster ?? Array.from(accounts.values()).some((a) => a.section.order !== null);

    // ---- 科目のフラグを読む
    const creditFlag = new Map<string, boolean | null>();
    const balanceFlag = new Map<string, boolean | null>();
    for (const account of sorted) {
        const credit = parseFlag(account.creditFlag);
        if ((account.creditFlag ?? null) !== null && credit === null) warn(`貸方フラグ「${account.creditFlag}」が読めない（${account.name}）`);
        const balance = parseFlag(account.balanceFlag);
        if ((account.balanceFlag ?? null) !== null && balance === null) warn(`残高フラグ「${account.balanceFlag}」が読めない（${account.name}）`);
        creditFlag.set(account.code, credit);
        balanceFlag.set(account.code, balance);
    }

    // ---- 区分の性質は、科目のフラグの多数で決める（名前では決めない）
    /** 多数。null のフラグは数えない。同数は null */
    const majority = (
        accounts: AccountRecord[],
        flagOf: (a: AccountRecord) => boolean | null,
        weightOf: (a: AccountRecord) => number
    ): boolean | null => {
        let yes = 0;
        let no = 0;
        for (const a of accounts) {
            const v = flagOf(a);
            if (v === true) yes += weightOf(a);
            else if (v === false) no += weightOf(a);
        }
        return yes > no ? true : no > yes ? false : null;
    };
    /**
     * 向きの重みは金額（すべての月・イベントの絶対値の和）。科目の数だと、値引・戻り・割戻の科目が多い区分や、フィルターで顔ぶれが
     * 変わった区分が反転しうる。金額が無ければ（どの科目も 0）科目の数
     */
    const size = (a: AccountRecord) => opts.magnitude?.(a.code) ?? 0;
    const unknownDirection: string[] = [];
    const unknownStock: string[] = [];
    for (const section of sectionMap.values()) {
        const candidates = section.accounts;
        // 残高の区分か：科目の数の多数（空の残高フラグはフローに数え、同数はフロー）。金額で数えると、付け忘れた大きな科目 1 つで
        // 区分ごとフローになる。空を数えないと、フローの区分に残高の科目が 1 つ混ざっただけで区分ごと残高になる。
        // 区分と合わない科目は足さずに名指しで知らせる（emitSection）
        section.stock = majority(candidates, (a) => balanceFlag.get(a.code) ?? false, () => 1) === true;
        // 向きの票は、区分と残高かフローかの同じ科目だけ（違う科目は区分の合計に足さない）。空の貸方フラグは数えない。
        // 同数は、並びで最初にフラグを入れた科目
        const voters = candidates.filter((a) => (balanceFlag.get(a.code) ?? false) === section.stock);
        const flagOf = (a: AccountRecord) => creditFlag.get(a.code) ?? null;
        section.credit = majority(voters, flagOf, voters.some((a) => size(a) > 0) ? size : () => 1) ?? voters.map(flagOf).find((v) => v !== null) ?? null;
        // 足さない区分：区分なし。名前（その他など）では決めない。向きの分からない区分は届いた値のまま足す
        const noCategory = section.label === NO_CATEGORY;
        section.other = noCategory;
        // 向きの分からない区分：貸方フラグの列を入れたのに、区分の科目の貸方フラグがどれも空の区分（列が無ければ知らせない）
        if (!noCategory && section.credit === null && flags.credit) unknownDirection.push(section.label);
        if (!section.other && !flags.balance) unknownStock.push(section.label);
    }
    if (unknownDirection.length > 0) {
        warn(
            `区分「${unknownDirection.slice(0, 3).join("」「")}」の向き（正常な残高が貸方か借方か）が分からない（区分の行の貸方フラグがどれも空）。届いた値のまま足し、差はプラスを良い向きとして色を付けた。向きをそろえて足すなら、貸方フラグを埋める（収益・負債・純資産は 1、費用・資産は 0。空は 0 でなく、区分の向きを継ぐ）`
        );
    }
    if (unknownStock.length > 0) {
        warn(
            `残高フラグの列が無いので、区分（${list(unknownStock)}）をフローとして四半期・通期で足した。貸借対照表のような残高（期末の値）の行があれば、残高フラグの列を入れる（損益だけの表なら、列を入れて空にしておけば知らせない）`
        );
    }

    // ---- 科目の性質（signs.ts が符号の持ち方をそろえるのに使う）
    const blankCredit: string[] = [];
    for (const section of sectionMap.values()) {
        for (const account of section.accounts) {
            // 空のフラグは区分の向き・フロー（残高は区分の多数では決めない）
            const stock = balanceFlag.get(account.code) ?? false;
            // 向きの分からない区分の科目は金額として符号をそろえない（届いた値のまま）
            const amount = !section.other && section.credit !== null;
            traits.set(account.code, {
                credit: creditFlag.get(account.code) ?? section.credit,
                stock,
                amount,
                inTotal: amount && stock === section.stock,
            });
        }
        // 区分の合計に足す金額の科目で、貸方フラグが空のもの（区分の向きを継いだ。名前から向きを当てないので、付け忘れなら区分の向きが崩れる）
        if (!section.other && section.credit !== null) {
            for (const a of section.accounts) if (traits.get(a.code)?.inTotal && creditFlag.get(a.code) === null) blankCredit.push(a.name);
        }
    }
    if (blankCredit.length > 0) {
        warn(`貸方フラグが空の行は、区分の向きにした（${list(blankCredit)}）。区分と逆の行（評価勘定）なら符号が逆になるので、貸方フラグを埋める`);
    }

    /** 区分の値の行のコード（段階の行が足す行） */
    const sectionValue = new Map<string, string>();
    /** 足さない区分の見出しの行のコード（指標の置く場所） */
    const sectionHead = new Map<string, string>();
    /** 中分類の小計の行のコード → 区分（書式ペインの選択肢で、区分をまたいで同じ名前の中分類を見分ける） */
    const groupSection = new Map<string, string>();
    const nameIndex = new Map<string, string | null>();
    const noteName = (name: string, code: string) => nameIndex.set(name, nameIndex.has(name) && nameIndex.get(name) !== code ? null : code);
    const displayed = new Set<string>();

    /**
     * 科目の行。区分の合計に足す科目は区分の向きで見せる（評価勘定は ▲）。足さない区分の科目は届いた値のまま・色なし。
     * 区分の合計に足さない科目（損益の区分の残高フラグの科目など）は自分の向きで見せる
     */
    const accountRow = (account: AccountRecord, section: Section): RowDef => {
        const trait = traits.get(account.code) ?? { credit: section.credit, stock: section.stock, amount: false, inTotal: false };
        noteName(account.name, account.code);
        noteName(account.code, account.code);
        displayed.add(account.code);
        const asIs = section.other || !trait.amount;
        const own = !asIs && !trait.inTotal;
        return add({
            code: account.code,
            name: account.name,
            type: "detail",
            sign: asIs ? 1 : signOf(own ? trait.credit : section.credit),
            // 届いた値のままの科目：区分なしは色なし、向きの分からない区分の科目はプラスが良い（goodOf）
            good: trait.stock || section.other ? 0 : asIs ? goodOf(null, false) : own ? goodOf(trait.credit, false) : goodOf(section.credit, section.stock),
            aggregation: trait.stock ? "stock" : "flow",
            format: AMOUNT_FORMAT,
        });
    };

    const emitAccount = (account: AccountRecord, section: Section, depth: number): RowDef => {
        const row = accountRow(account, section);
        display.push({ def: row, depth });
        return row;
    };

    const heading = (section: Section) => {
        const row = add({
            code: uniqueCode(`§head:区分:${section.label}`),
            name: section.label,
            type: "heading",
            sign: 1,
            good: 0,
            aggregation: "flow",
            format: AMOUNT_FORMAT,
            children: section.accounts.map((a) => a.code),
        });
        sectionHead.set(section.label, row.code);
        return row;
    };

    /** 区分の行を組んで、表示の並びに足す。段階の行が足す値の行は sectionValue に残す（足さない区分は残さない） */
    /** 表に出した区分（表の並び）。計算行の小計の範囲と、書式ペインの置く場所の選択肢 */
    const emitted: Section[] = [];
    const emitSection = (section: Section): void => {
        emitted.push(section);
        unflushed.push(section);
        const main = section.accounts;
        if (section.other) {
            // 足さない区分なので、見出しの下に並べるだけ。科目が 1 つで区分と同じ名前なら見出しも付けない
            if (main.length === 1 && main[0].name === section.label) {
                emitAccount(main[0], section, 0);
                return;
            }
            display.push({ def: heading(section), depth: 0 });
            for (const account of main) emitAccount(account, section, 1);
            return;
        }

        // 区分の合計に足さない科目：区分と残高・フローの違う科目（損益の区分の残高フラグの科目など。期末の値を月ごとに足すと嘘になる）
        const mismatch = main.filter((a) => traits.get(a.code)?.stock !== section.stock);
        if (mismatch.length > 0) {
            warn(
                section.stock
                    ? `残高フラグが 0 か空の行は、残高の区分「${section.label}」の合計と段階の行に足さない（${list(mismatch.map((a) => a.name))}）`
                    : `残高フラグが 1 の行は、区分「${section.label}」の合計と段階の行に足さない（${list(mismatch.map((a) => a.name))}）`
            );
        }
        const summable = (code: string) => !mismatch.some((a) => a.code === code);

        // 足せる科目が無い区分は、その他の区分と同じく見出しの下に並べるだけ（小計は 0 と出てしまう）
        if (!main.some((a) => summable(a.code))) {
            const bare = main.length === 1 && main[0].name === section.label;
            if (!bare) display.push({ def: heading(section), depth: 0 });
            for (const account of main) emitAccount(account, section, bare ? 0 : 1);
            return;
        }

        // 科目が 1 つで区分と同じ名前（科目名だけの表の区分も）：小計を付けず、その科目を区分の行にする
        const inner = (a: AccountRecord) => innerGroups.get(a.code) ?? [];
        if (main.length === 1 && (main[0].name === section.label || groupsOf(main[0]).length === 0) && inner(main[0]).every((g) => g === null)) {
            emitAccount(main[0], section, 0);
            sectionValue.set(section.label, main[0].code);
            noteName(section.label, main[0].code);
            return;
        }

        const sumRow = (code: string, name: string, children: string[]): RowDef =>
            add({
                code,
                name,
                type: "subtotal",
                sign: signOf(section.credit),
                good: goodOf(section.credit, section.stock),
                aggregation: section.stock ? "stock" : "flow",
                format: AMOUNT_FORMAT,
                children,
                summands: children.filter(summable).map((c) => ({ code: c, weight: 1 })),
            });

        // 区分より下の段ごとの小計（中分類…）。段の値で分け、並びはその値の最初の科目の位置。値の空の科目は 1 つ上の段の子
        type Child = { code: string; emit: () => void };
        const level = (accounts: AccountRecord[], at: number, depth: number, path: string[]): Child[] => {
            // 段の値の空の行：下の段にも値が無ければその行だけ、下の段に値があれば 1 つにまとめて下の段で分ける
            // （1 行ずつ下の段へ送ると、同じ下の段の値が別々の小計になった）
            const parts: Array<{ name: string | null; leaf?: AccountRecord; accounts: AccountRecord[] }> = [];
            for (const account of accounts) {
                const name = inner(account)[at] ?? null;
                const leaf = name === null && inner(account).slice(at + 1).every((g) => g === null);
                const part = leaf ? undefined : parts.find((p) => p.name === name && p.leaf === undefined);
                if (part) part.accounts.push(account);
                else parts.push({ name, leaf: leaf ? account : undefined, accounts: [account] });
            }
            return parts.flatMap((part): Child[] => {
                if (part.leaf) {
                    const account = part.leaf;
                    return [{ code: account.code, emit: () => emitAccount(account, section, depth) }];
                }
                // 空の段も道筋に残す（中の段の名前と、空の段の下の名前が同じでも、届く順に依らず同じコードになる）
                if (part.name === null) return level(part.accounts, at + 1, depth, [...path, ""]);
                // 足せる科目の無い段は小計を付けない（足すものが無い）。下の段はそのまま組む
                if (!part.accounts.some((a) => summable(a.code))) return level(part.accounts, at + 1, depth, path);
                const name = part.name;
                const groupCode = uniqueCode(`§grp:${[section.label, ...path, name].join(":")}`);
                groupSection.set(groupCode, section.label);
                const kids = level(part.accounts, at + 1, depth + 1, [...path, name]);
                return [
                    {
                        code: groupCode,
                        emit: () => {
                            const groupRow = sumRow(groupCode, name, kids.map((k) => k.code));
                            noteName(name, groupCode);
                            if (opts.position === "above") display.push({ def: groupRow, depth });
                            kids.forEach((k) => k.emit());
                            if (opts.position === "below") display.push({ def: groupRow, depth });
                        },
                    },
                ];
            });
        };
        const sectionCode = uniqueCode(`§sec:${section.label}`);
        const top = level(main, 0, 1, []);
        const children = top.map((k) => k.code);
        const body = top.map((k) => k.emit);
        const sectionRow = sumRow(sectionCode, section.label, children);
        if (opts.position === "above") display.push({ def: sectionRow, depth: 0 });
        body.forEach((emit) => emit());
        if (opts.position === "below") display.push({ def: sectionRow, depth: 0 });
        sectionValue.set(section.label, sectionCode);
        noteName(section.label, sectionCode);
    };

    /**
     * 小計の行（書式ペインの計算行の小計）。借方プラスのデータの値を足し、足す範囲の最初の区分の向きで見せる
     * （営業利益 = −(売上高 + 売上原価 + 販管費)、資産合計 = 流動資産 + 固定資産）。期末かどうかは足す区分で決める
     */
    const emitSubtotal = (name: string, sections: Section[], codeBase: string): RowDef | null => {
        const isTotal = codeBase === TOTAL_KEY;
        const what = isTotal ? `合計行「${name}」` : `計算行「${name}」`;
        const summed = sections.filter((sec) => !sec.other && sectionValue.has(sec.label));
        // 向きの分かる区分と分からない区分は一緒に足せない（借方プラスにそろえた値と届いたままの値が混ざり、売上原価を引かない
        // 売上総利益のような値になる）ので、行ごと出さない（収益にだけ ON を入れ、費用を空にした科目の表で起きる）。
        // どの区分も向きが分からなければ、届いた値のまま足す（貸方フラグを入れない表）
        const unknown = summed.filter((sec) => sec.credit === null);
        if (unknown.length > 0 && unknown.length < summed.length) {
            warn(`${what}は、向きの分からない区分（${list(unknown.map((sec) => sec.label))}）を足す範囲に含むので出さなかった。区分の行の貸方フラグを埋める`);
            return null;
        }
        if (summed.length === 0) {
            warn(`${what}に足す区分が無い（その他の区分だけ）。出さなかった`);
            return null;
        }
        const stock = summed.every((sec) => sec.stock);
        if (!stock && summed.some((sec) => sec.stock)) {
            warn(
                isTotal
                    ? `${what}は、フローの区分と残高の区分をまたいで足している。四半期・通期では残高も月ごとに足される。合計行を非表示にするか、損益と貸借対照表を別の表にする`
                    : `${what}は、フローの区分と残高の区分をまたいで足している。四半期・通期では残高も月ごとに足される。計算行の「開始位置」で、損益と貸借対照表の間を切る`
            );
        }
        // 計算行は足す範囲の最初の区分の向き。合計行は、貸方の区分があれば貸方（収益と費用を足すと利益。1 段の表は行の順序で費用を先に置ける）
        const credit = isTotal ? (summed.some((sec) => sec.credit === true) ? true : summed[0].credit) : summed[0].credit;
        const code = uniqueCode(codeBase);
        const row = add({
            code,
            name,
            type: "step",
            sign: signOf(credit),
            good: goodOf(credit, stock),
            aggregation: stock ? "stock" : "flow",
            format: AMOUNT_FORMAT,
            summands: summed.map((sec) => ({ code: sectionValue.get(sec.label)!, weight: 1 })),
        });
        noteName(name, code);
        display.push({ def: row, depth: 0 });
        return row;
    };

    /** 比率の行。分子・分母は行のキー（区分は「§sec:区分」、ほかは行のコード）。行を組んだあとで結ぶ */
    const pendingRatios: Array<{ row: RowDef; numerator: string; denominator: string }> = [];
    const emitRatio = (name: string, numerator: string, denominator: string, format: RowFormat, good: GoodDirection, codeBase: string, positiveDenominator: boolean, positiveNumerator = false): RowDef => {
        const row = add({ code: uniqueCode(codeBase), name, type: "calc", sign: 1, good, aggregation: "calc", format });
        if (positiveDenominator) row.positiveDenominator = true;
        if (positiveNumerator) row.positiveNumerator = true;
        display.push({ def: row, depth: 0 });
        pendingRatios.push({ row, numerator, denominator });
        return row;
    };
    /** 比率の書式。比率の値は表示単位で割らない（客単価 1,770 円を千円で割らない）。字の無い形は、その桁の数として出す */
    const ratioFormat = (text: string | null, name: string): RowFormat => {
        if (!text) return PERCENT_FORMAT;
        const parsed = parseRowFormat(text);
        if (parsed.ok) return parsed.format.kind === "amount" ? { ...parsed.format, kind: "number" } : parsed.format;
        warn(`計算行「${name}」の書式「${text}」が読めない。0.0% にした`);
        return PERCENT_FORMAT;
    };

    // ---- 書式ペインの計算行。置く場所の区分の後か表の最後に、書式ペインの並びで出す（次の区分を出す直前、flushCalc）
    const calcSpecs = (opts.calcRows ?? []).filter((spec) => {
        if (spec.name.trim() !== "") return true;
        warn(`計算行 ${spec.slot} の名前が空。出さなかった`);
        return false;
    });
    const calcDone = new Set<CalcRowSpec>();
    /** 計算行を表の最後に出す（置く場所へは呼び出し側が動かす）。出せなければ null */
    const emitCalc = (spec: CalcRowSpec): RowDef | null => {
        calcDone.add(spec);
        if (spec.kind === "ratio") {
            if (!spec.numerator || !spec.denominator) {
                warn(`計算行「${spec.name}」の分子か分母が空。出さなかった`);
                return null;
            }
            return emitRatio(spec.name, spec.numerator, spec.denominator, ratioFormat(spec.format, spec.name), spec.good, CALC_KEY + spec.slot, spec.positiveDenominator === true, spec.positiveNumerator === true);
        }
        // 小計：どこからの区分から、置く場所の区分まで（表の並び。どこからの既定は表の最初、置く場所は表の最後も選べる）
        const anchor = anchors.get(spec);
        const end = anchor ? emitted.indexOf(anchor) : emitted.length - 1;
        let start = spec.from === null ? 0 : emitted.findIndex((sec) => sec.label === spec.from);
        // 開始の区分が表に無い：選んだときの並びで、開始より後で最初に出ている区分から
        const fromAt = spec.from !== null && !sectionMap.has(spec.from) ? (spec.fromSequence?.indexOf(spec.from) ?? -1) : -1;
        const fromMoved = fromAt >= 0;
        if (fromMoved) {
            const first = spec.fromSequence!.slice(fromAt).find((label) => sectionMap.has(label));
            start = first === undefined ? -1 : emitted.findIndex((sec) => sec.label === first);
        }
        if (start < 0 || start > end) {
            // 位置で寄せた範囲に、出ている区分が 1 つも無い（フィルターで消えた）。表が空のときと同じく知らせない
            if (fromMoved || (spec.after !== null && !sectionMap.has(spec.after))) return null;
            warn(
                spec.from !== null && sectionMap.has(spec.from)
                    ? `計算行「${spec.name}」の開始位置の区分「${spec.from}」が、終了位置より後にある。出さなかった`
                    : `計算行「${spec.name}」の開始位置の区分「${spec.from}」が表に無い。出さなかった`
            );
            return null;
        }
        return emitSubtotal(spec.name, emitted.slice(start, end + 1), CALC_KEY + spec.slot);
    };
    /** 出したが、まだ計算行を出していない区分 */
    let unflushed: Section[] = [];
    const flushCalc = () => {
        const done = unflushed;
        unflushed = [];
        // 挿入位置を選んだ計算行は、ここでは出さない（表を組んだあと、指標と一緒に置く場所へ置く）
        for (const section of done) for (const spec of calcSpecs) if (!calcDone.has(spec) && !spec.place && anchors.get(spec) === section) emitCalc(spec);
    };

    let blanks = 0;
    const blank = () => display.push({ def: add({ code: `§blank:${blanks++}`, name: "", type: "blank", sign: 1, good: 0, aggregation: "flow", format: AMOUNT_FORMAT }), depth: 0 });

    // ---- 区分を並べる：区分マスタの区分の並び → 区分の最初の科目の並び。並びの空の区分（区分の並びの列を入れたとき）と区分なしは最後
    const sections = Array.from(sectionMap.values());
    const unlinked = useMaster ? sections.filter((sec) => sec.master.order === null && sec.label !== NO_CATEGORY) : [];
    if (unlinked.length > 0) {
        warn(`区分の並びが空の区分がある（${list(unlinked.map((sec) => sec.label))}）。最後に並べた。区分マスタの区分の名前を行の区分とそろえる`);
    }
    const last = (sec: Section) => (unlinked.includes(sec) ? 1 : 0) + (sec.label === NO_CATEGORY ? 2 : 0);
    sections.sort(
        (a, b) =>
            last(a) - last(b) || (a.master.order ?? Number.POSITIVE_INFINITY) - (b.master.order ?? Number.POSITIVE_INFINITY) || byOrder(a.accounts[0], b.accounts[0])
    );
    // 計算行を置く区分（小計はここまで足す）。undefined は置けない、null は表の最後。終了の区分が表に無ければ、選んだときの並びで
    // 終了より前で最後に出ている区分の後ろに置く（外のフィルターで区分の科目が全部値なしになり、区分ごと消えたとき）
    const anchors = new Map<CalcRowSpec, Section | null | undefined>();
    for (const spec of calcSpecs) {
        if (spec.after === null) {
            anchors.set(spec, null);
            continue;
        }
        let anchor = sectionMap.get(spec.after);
        const afterAt = anchor ? -1 : (spec.afterSequence?.indexOf(spec.after) ?? -1);
        if (afterAt >= 0) {
            const lastShown = spec.afterSequence!.slice(0, afterAt + 1).reverse().find((label) => sectionMap.has(label));
            anchor = lastShown === undefined ? undefined : sectionMap.get(lastShown);
        }
        anchors.set(spec, anchor);
    }
    for (const section of sections) {
        flushCalc();
        emitSection(section);
    }
    flushCalc();

    // ---- すべての区分を足した合計行（木の根）。区分が 2 つ以上のとき。上に置く表は表の先頭、下に置く表は区分と計算行の後ろ
    const summedSections = emitted.filter((sec) => !sec.other && sectionValue.has(sec.label));
    if (opts.totalRow && summedSections.length >= 2) {
        const at = display.length;
        const totalName = opts.totalName || TOTAL_NAME;
        const total = emitSubtotal(totalName, summedSections, TOTAL_KEY);
        if (total && opts.position === "above") display.unshift(...display.splice(at, 1));
        const left = emitted.filter((sec) => sec.other && sec.accounts.length > 0);
        if (total && left.length > 0) warn(`合計行「${totalName}」に、区分の無い行（${list(left.flatMap((sec) => sec.accounts.map((a) => a.name)))}）は足していない。区分を入れると足す`);
    }

    // 表の最後に置く計算行。合計行のあとに作る（合計行は区分をまとめる木の根で、先に作った計算行は根のまとまりより上に並んだ）。置く場所の区分が表に無い計算行は出さない（フィルターで区分が消えたときも）。
    // 表が空（フィルターで科目が無い）なら、どの行も出さず、知らせもしない
    for (const spec of emitted.length > 0 ? calcSpecs : []) {
        if (calcDone.has(spec) || spec.place) continue;
        if (anchors.get(spec) === null) emitCalc(spec);
        // 位置を保存した計算行で、範囲の区分が 1 つも出ていない（フィルターで消えた）なら、表が空のときと同じく知らせない
        else if (!spec.afterSequence?.includes(spec.after!)) warn(`計算行「${spec.name}」の挿入位置の区分「${spec.after}」が表に無い。出さなかった`);
    }

    // ---- 表に置けなかった科目は無いはずだが、落とさずに最後に出して知らせる
    const missing = sorted.filter((a) => !displayed.has(a.code));
    if (missing.length > 0) {
        warn(`表に置けなかった行がある（${list(missing.map((a) => a.name))}）。足さずに最後に並べた`);
        const other: Section = { label: "（置けなかった行）", credit: null, stock: false, other: true, accounts: missing, master: missing[0].section };
        blank();
        display.push({ def: add({ code: uniqueCode("§head:置けなかった行"), name: other.label, type: "heading", sign: 1, good: 0, aggregation: "flow", format: AMOUNT_FORMAT }), depth: 0 });
        for (const account of missing) display.push({ def: accountRow(account, other), depth: 1 });
    }

    // ---- 指標の行：書式ペインのメジャーごとの置く場所に置く。置く場所が別の指標なら、その指標を置いてから置く
    const indicatorNames = new Map((opts.indicators ?? []).map((spec) => [spec.code, spec.name]));
    /** 表に出さない指標のコード（行の定義はあるが並びに無いので、置く場所にできない） */
    const hiddenCodes = new Set<string>();
    /** 置く場所のキー → 行のコード。区分は区分の値の行（足さない区分は見出し） */
    const placeOf = (key: string): string | undefined => {
        if (key.startsWith(SECTION_KEY)) {
            const label = key.slice(SECTION_KEY.length);
            return sectionValue.get(label) ?? sectionHead.get(label);
        }
        return rows.has(key) && !hiddenCodes.has(key) ? key : undefined;
    };
    /** 置く場所の名前（警告に出す。書式ペインの選択肢の名前にそろえる） */
    const placeLabel = (key: string) =>
        key.startsWith(SECTION_KEY)
            ? key.slice(SECTION_KEY.length)
            : key.startsWith(CALC_KEY)
              ? `計算行 ${key.slice(CALC_KEY.length)}`
              : key.startsWith(INDICATOR_KEY)
                ? (indicatorNames.get(key) ?? key.slice(INDICATOR_KEY.length))
                : key.startsWith(OTHERS_KEY)
                  ? `${rows.get(key.slice(OTHERS_KEY.length))?.name ?? key.slice(OTHERS_KEY.length)}の最後（その他の後ろ）`
                  : (rows.get(key)?.name ?? key);
    /**
     * 行のうち（親の行のコード → うちの行のコード）。区分・中分類の合計行と計算行の小計のうちは、親の子（children）にしない
     * （子にすると囲みの帯が合計行の下まで伸び、下囲みの底が合計行でなくなる）ので、ここで持つ
     */
    const attached = new Map<string, string[]>();
    /** 行と、その下の行（子・孫・うち）の並びの最後の位置 */
    const blockEnd = (code: string): number => {
        const positions = new Map(display.map((d, i): [string, number] => [d.def.code, i]));
        let end = positions.get(code) ?? -1;
        const walk = (parent: string) => {
            for (const child of [...(rows.get(parent)?.children ?? []), ...(attached.get(parent) ?? [])]) {
                const at = positions.get(child);
                if (at !== undefined && at > end) end = at;
                walk(child);
            }
        };
        walk(code);
        return end;
    };
    /** 行の後ろに置いた指標（置く場所の行のコード → 指標の行のコード） */
    const following = new Map<string, string[]>();
    /** 置く場所の行の後ろに最後に置いた指標（同じ行の後ろに置いた指標を、書式ペインの並びで並べる） */
    const afterTail = new Map<string, string>();
    /** 行のうちに最後に置いた指標（同じ行のうちを、書式ペインの並びで並べる） */
    const underTail = new Map<string, string>();
    /** 表の最初に置いた指標の数（表の最初の指標どうしは書式ペインの並びで並べる） */
    let atStart = 0;
    const othersAfter = new Map<string, string[]>();
    /** 「その他の後ろ」：親の子（区分・中分類の中の行）の最後の後ろに、子と同じ深さで置く。その他ができたら picks.ts がその他の後ろへ移す */
    const placeAfterOthers = (spec: IndicatorSpec, parent: RowDef) => {
        if (spec.mode === "under") warn(`指標「${spec.name}」は「${parent.name}」のその他のうちにできない。後ろに置いた`);
        const kids = parent.type === "subtotal" ? parent.children : parent.summands.map((s) => s.code);
        const positions = new Map(display.map((d, i): [string, number] => [d.def.code, i]));
        const shown = kids.filter((code) => positions.has(code));
        const last = shown.reduce<string | undefined>((best, code) => (best === undefined || blockEnd(code) > blockEnd(best) ? code : best), undefined);
        const row = add({ code: spec.code, name: spec.name, type: "measure", sign: 1, good: spec.good, aggregation: spec.aggregation, format: spec.format });
        noteName(spec.name, spec.code);
        if (last === undefined) {
            display.push({ def: row, depth: 0 });
            return;
        }
        const tail = afterTail.get(OTHERS_KEY + parent.code);
        const at = tail !== undefined ? blockEnd(tail) : Math.max(blockEnd(last), maxOf((following.get(last) ?? []).map(blockEnd)));
        display.splice(at + 1, 0, { def: row, depth: display[positions.get(last)!].depth });
        afterTail.set(OTHERS_KEY + parent.code, row.code);
        following.set(last, [...(following.get(last) ?? []), row.code]);
        othersAfter.set(parent.code, [...(othersAfter.get(parent.code) ?? []), row.code]);
    };
    const placeIndicator = (spec: IndicatorSpec, target: string | null) => {
        const parent = target === null ? undefined : rows.get(target);
        let mode = spec.mode;
        if (mode === "under" && parent && (parent.type === "calc" || parent.type === "heading")) {
            warn(`指標「${spec.name}」は「${parent.name}」のうちにできない（比率・見出しの行）。後ろに置いた`);
            mode = "after";
        }
        if (mode === "under" && parent) {
            // うち：親の行の下（親のうちの後ろ）に 1 段深く。見せ方は親に合わせる
            let row: RowDef;
            if (parent.type === "measure" || (parent.type === "breakdown" && !traits.has(parent.code))) {
                // 指標の行のうち：値は届いたまま。集計・書式・良し悪しは親の指標と同じ
                row = add({ code: spec.code, name: spec.name, type: "breakdown", sign: 1, good: parent.good, aggregation: parent.aggregation, format: parent.format });
            } else if (spec.format.kind !== "amount") {
                // 金額の行のうちに置いた、金額でない指標（書式に h・人・% などを書いた指標）：値は届いたまま使う（符号を裏返さず、書式・集計は
                // 指標のまま）。前は金額の持ち方とみなしたので、時間を百万円で割り、親が貸方なら符号も裏返した（通し確認の 9。2026-10-17
                // ユーザー「うちでもとどいたままでいいんじゃない？」）。区分の合計にも親の合計にも足さない（traits を持たない）
                row = add({ code: spec.code, name: spec.name, type: "breakdown", sign: 1, good: parent.good, aggregation: spec.aggregation, format: spec.format });
            } else {
                // 金額の行のうち：値は金額と同じ持ち方（CALCULATE([金額], 製品[区分] = "新製品") の形）なので、親の性質で借方プラスにそろえ
                // （signs.ts）、親の行と同じ向きで見せる。区分の合計にも親の合計にも足さない
                const parentTrait = traits.get(parent.code);
                const stock = parent.aggregation === "stock";
                traits.set(spec.code, { credit: parentTrait ? parentTrait.credit : parent.sign === -1, stock, amount: parentTrait ? parentTrait.amount : true, inTotal: false });
                row = add({ code: spec.code, name: spec.name, type: "breakdown", sign: parent.sign, good: parent.good, aggregation: stock ? "stock" : "flow", format: parent.format });
            }
            const depth = display.find((d) => d.def.code === parent.code)!.depth + 1;
            display.splice(blockEnd(underTail.get(parent.code) ?? parent.code) + 1, 0, { def: row, depth });
            underTail.set(parent.code, row.code);
            attached.set(parent.code, [...(attached.get(parent.code) ?? []), row.code]);
            // 科目・指標の行のうちは子にする（区分の囲みの帯に入る）。合計行・計算行の小計のうちは子にしない
            if (parent.type !== "subtotal" && parent.type !== "step") parent.children.push(row.code);
            noteName(spec.name, spec.code);
            return;
        }
        const row = add({ code: spec.code, name: spec.name, type: "measure", sign: 1, good: spec.good, aggregation: spec.aggregation, format: spec.format });
        noteName(spec.name, spec.code);
        if (!parent) {
            if (spec.atStart) display.splice(atStart++, 0, { def: row, depth: 0 });
            else display.push({ def: row, depth: 0 });
            emitLevels(spec, row);
            return;
        }
        // 後ろ：置く場所の行とその下の行（子・うち）の後ろに、置く場所の行と同じ深さで
        const depth = display.find((d) => d.def.code === parent.code)!.depth;
        display.splice(blockEnd(afterTail.get(parent.code) ?? parent.code) + 1, 0, { def: row, depth });
        afterTail.set(parent.code, row.code);
        following.set(parent.code, [...(following.get(parent.code) ?? []), row.code]);
        emitLevels(spec, row);
    };
    /**
     * 指標の行の下の「行」の階層：区分 → 中分類 → 行の木を、値のある節だけで組み、指標の行の子にする（開き閉じできる）。
     * 親は 1 つ上の段の節。空の段（区分より下）は行にせず、その下を上の段の子にする（科目の木と同じ）。空の区分は「区分なし」で最後。
     * 子が 1 つで同じ名前の行なら、その行を段の行にする（科目の木と同じ）。値は節ごとに Power BI が計算した値で、子を足さない。
     * 見せ方（集計・書式・良し悪し）は指標の行と同じ。名前で探す分子・分母や書式ペインの選択肢には入れない（科目と同じ名前になるので）
     */
    const emitLevels = (spec: IndicatorSpec, parent: RowDef) => {
        const levels = spec.levels ?? [];
        if (levels.length === 0) return;
        type Node = { level: IndicatorLevel; kids: Node[] };
        const keyOf = (trail: Array<string | null>) => JSON.stringify(trail);
        const groups = new Map(levels.filter((l) => l.account === null).map((l): [string, IndicatorLevel] => [keyOf(l.trail), l]));
        const nodes = new Map(levels.map((l): [IndicatorLevel, Node] => [l, { level: l, kids: [] }]));
        /** 行にできる区分・中分類：区分（空なら区分なし）と、空でない中分類 */
        const usable = (trail: Array<string | null>) => trail.length === 1 || trail[trail.length - 1] !== null;
        const roots: Node[] = [];
        for (const level of levels) {
            if (level.account === null && !usable(level.trail)) continue;
            let above: Node | undefined;
            for (let j = level.trail.length - 1; j >= 1 && above === undefined; j--) {
                const prefix = level.trail.slice(0, j);
                const group = groups.get(keyOf(prefix));
                if (group && usable(prefix)) above = nodes.get(group);
            }
            (above ? above.kids : roots).push(nodes.get(level)!);
        }
        const nameOf = (node: Node) => node.level.trail[node.level.trail.length - 1] ?? NO_CATEGORY;
        const ranks = new Map<Node, number>();
        const rank = (node: Node): number => {
            let value = ranks.get(node);
            if (value === undefined) ranks.set(node, (value = Math.min(node.level.order, minOf(node.kids.map(rank)))));
            return value;
        };
        const noCategory = (node: Node) => node.level.account === null && node.level.trail.length === 1 && node.level.trail[0] === null;
        const sorted = (list: Node[]) => [...list].sort((a, b) => Number(noCategory(a)) - Number(noCategory(b)) || rank(a) - rank(b));
        const depth = display.find((d) => d.def.code === parent.code)!.depth;
        const out: DisplayRow[] = [];
        const emit = (node: Node, at: number): string => {
            const only = node.kids.length === 1 ? node.kids[0] : undefined;
            const shown = node.level.account === null && only && only.level.account !== null && only.kids.length === 0 && nameOf(only) === nameOf(node) ? only : node;
            const row = add({ code: shown.level.code, name: nameOf(shown), type: "measure", sign: 1, good: spec.good, aggregation: spec.aggregation, format: spec.format });
            out.push({ def: row, depth: at });
            row.children = sorted(shown.kids).map((kid) => emit(kid, at + 1));
            return row.code;
        };
        parent.children.push(...sorted(roots).map((node) => emit(node, depth + 1)));
        display.splice(display.findIndex((d) => d.def.code === parent.code) + 1, 0, ...out);
    };
    // 表に出さない指標：行の定義だけ作り（値は計算行が読む）、並びには入れない。置く場所は見ない
    const hiddenIndicators: RowDef[] = [];
    for (const spec of emitted.length > 0 ? (opts.indicators ?? []).filter((s) => s.mode === "hidden") : []) {
        if (rows.has(spec.code)) continue;
        hiddenCodes.add(spec.code);
        hiddenIndicators.push(add({ code: spec.code, name: spec.name, type: "measure", sign: 1, good: spec.good, aggregation: spec.aggregation, format: spec.format }));
        noteName(spec.name, spec.code);
    }
    /**
     * 挿入位置を選んだ計算行を置く。終了位置（小計の範囲）は区分の並びで決め、行は表の最後に作ってから置く場所へ動かす。
     * 置く場所が別の計算行・指標でまだ置いていなければ "wait"
     */
    const placeCalc = (spec: CalcRowSpec, waitFor: (code: string) => boolean): "done" | "wait" => {
        const place = spec.place!;
        let target: string | undefined;
        if (place.target !== null) {
            let key = place.target;
            // 区分が表に無い：選んだときの並びで、その区分より前で最後に出ている区分の後ろ。どれも出ていなければ（フィルターで消えた）知らせない
            if (key.startsWith(SECTION_KEY) && !sectionMap.has(key.slice(SECTION_KEY.length)) && place.sequence) {
                const at = place.sequence.indexOf(key.slice(SECTION_KEY.length));
                const shown = at >= 0 ? place.sequence.slice(0, at + 1).reverse().find((label) => sectionMap.has(label)) : undefined;
                if (at >= 0 && shown === undefined) {
                    calcDone.add(spec);
                    return "done";
                }
                if (shown !== undefined) key = SECTION_KEY + shown;
            }
            target = placeOf(key);
            if (target === undefined) {
                if (waitFor(key)) return "wait";
                calcDone.add(spec);
                if (hiddenCodes.has(key)) warn(`計算行「${spec.name}」の挿入位置「${placeLabel(key)}」は表に出さない指標なので、置けない。出さなかった`);
                else warn(`計算行「${spec.name}」の挿入位置「${placeLabel(key)}」が表に無い。出さなかった`);
                return "done";
            }
        }
        // 小計の終了位置の区分が表に無く、並びでも寄せられない：前の版と同じく知らせて出さない
        if (spec.kind === "subtotal" && spec.after !== null && anchors.get(spec) === undefined) {
            calcDone.add(spec);
            if (!spec.afterSequence?.includes(spec.after)) warn(`計算行「${spec.name}」の終了位置の区分「${spec.after}」が表に無い。出さなかった`);
            return "done";
        }
        const row = emitCalc(spec);
        if (!row) return "done";
        const [item] = display.splice(display.findIndex((d) => d.def === row), 1);
        if (target === undefined) {
            display.splice(place.atStart ? atStart++ : display.length, 0, item);
            return "done";
        }
        // 後ろ：置く場所の行とその下の行（子・うち・後ろに置いた行）の後ろに、置く場所の行と同じ深さで
        item.depth = display.find((d) => d.def.code === target)!.depth;
        display.splice(blockEnd(afterTail.get(target) ?? target) + 1, 0, item);
        afterTail.set(target, row.code);
        following.set(target, [...(following.get(target) ?? []), row.code]);
        return "done";
    };
    // 表が空（フィルターで科目が無い）なら、挿入位置を選んだ計算行も指標も出さず、知らせない
    let pendingCalc = emitted.length > 0 ? calcSpecs.filter((spec) => spec.place && !calcDone.has(spec)) : [];
    let pending = emitted.length > 0 ? (opts.indicators ?? []).filter((s) => s.mode !== "hidden") : [];
    while (pending.length > 0 || pendingCalc.length > 0) {
        const waiting: IndicatorSpec[] = [];
        const waitingCalc: CalcRowSpec[] = [];
        /** 置く場所が、まだ置いていない計算行か指標か */
        const notYet = (self: CalcRowSpec | IndicatorSpec) => (key: string) =>
            pendingCalc.some((p) => p !== self && CALC_KEY + p.slot === key) || pending.some((p) => p !== self && p.code === key);
        for (const spec of pendingCalc) if (placeCalc(spec, notYet(spec)) === "wait") waitingCalc.push(spec);
        for (const spec of pending) {
            if (rows.has(spec.code)) {
                warn(`指標「${spec.name}」が 2 つある。最初のものを出した`);
                continue;
            }
            if (spec.target === null) {
                placeIndicator(spec, null);
                continue;
            }
            if (spec.target.startsWith(OTHERS_KEY)) {
                const parent = rows.get(spec.target.slice(OTHERS_KEY.length));
                if (parent && (parent.type === "subtotal" || parent.code === TOTAL_KEY) && display.some((d) => d.def.code === parent.code)) placeAfterOthers(spec, parent);
                else warn(`指標「${spec.name}」の挿入位置「${placeLabel(spec.target)}」が表に無い。出さなかった`);
                continue;
            }
            const target = placeOf(spec.target);
            if (target !== undefined) placeIndicator(spec, target);
            // 置く場所の指標・計算行をまだ置いていない（後ろの指標のうち・後ろに置いた）なら、次の回で置く
            else if (notYet(spec)(spec.target)) waiting.push(spec);
            else if (hiddenCodes.has(spec.target)) warn(`指標「${spec.name}」の挿入位置「${placeLabel(spec.target)}」は表に出さない指標なので、置けない。出さなかった`);
            else warn(`指標「${spec.name}」の挿入位置「${placeLabel(spec.target)}」が表に無い。出さなかった`);
        }
        if (waiting.length === pending.length && waitingCalc.length === pendingCalc.length) {
            // どれも置けない：置く場所が輪になっている
            const names = [...waitingCalc.map((spec) => spec.name), ...waiting.map((spec) => spec.name)];
            warn(`${waitingCalc.length === 0 ? "指標" : waiting.length === 0 ? "計算行" : "計算行と指標"}の挿入位置が輪になっている（${list(names)}）。出さなかった`);
            for (const spec of waitingCalc) calcDone.add(spec);
            break;
        }
        pending = waiting;
        pendingCalc = waitingCalc;
    }

    // ---- 空の月を 0 とみなす指標：指標の行と、その行の階層の行に印を付ける（差の計算が読む）
    const blankZeroCodes = new Set((opts.indicators ?? []).filter((spec) => spec.blankZero).map((spec) => spec.code));
    if (blankZeroCodes.size > 0) for (const def of rows.values()) if (blankZeroCodes.has(indicatorOfLevel(def.code))) def.blankZero = true;

    // ---- 比率の行の分子・分母を行に結ぶ。キーは区分（§sec:区分）か行のコード。見つからなければ名前でも探す。比率の行は指さない（輪になる）
    for (const { row, numerator, denominator } of pendingRatios) {
        const resolve = (key: string): string | null => {
            const isSection = key.startsWith(SECTION_KEY);
            // 警告に出す名前は書式ペインと同じ（区分は区分の名前、書式ペインの行は「計算行 N」、指標はメジャーの名前、科目はコード）
            const label = isSection || key.startsWith(CALC_KEY) || key.startsWith(INDICATOR_KEY) ? placeLabel(key) : key;
            const found = (isSection ? sectionValue.get(key.slice(SECTION_KEY.length)) : undefined) ?? (rows.has(key) ? key : nameIndex.has(key) ? nameIndex.get(key) : undefined);
            if (found !== undefined && found !== null && rows.get(found)?.type === "calc") {
                warn(`割り算の行「${row.name}」の「${label}」は割り算の行なので、分子・分母にできない。空欄にした`);
                return null;
            }
            if (found === undefined) warn(`割り算の行「${row.name}」の「${label}」が表に無い。空欄にした`);
            else if (found === null) warn(`割り算の行「${row.name}」の「${label}」は同じ名前の行が 2 つ以上あり決められない`);
            return found ?? null;
        };
        const num = resolve(numerator);
        const den = resolve(denominator);
        if (num === null || den === null) continue;
        try {
            row.formula = parseFormula(`[${num}] / [${den}]`);
            row.refs = [num, den];
        } catch (error) {
            warn(`割り算の行が組めない（${row.name}：${error instanceof FormulaError ? error.message : String(error)}）`);
        }
    }

    // ---- 段階の行の二重線は、続く段階の無い最後の合計だけ（損益計算書の当期純利益、貸借対照表の資産合計と負債純資産合計）。
    // 後の段階の行が自分の足す区分をすべて足していれば途中の段階
    const steps = display.filter(({ def }) => def.type === "step").map(({ def }) => def);
    steps.forEach((step, i) => {
        const later = steps.slice(i + 1);
        if (later.some((next) => step.summands.every((s) => next.summands.some((n) => n.code === s.code)))) step.continued = true;
    });

    // ---- 書式ペインに出すもの：計算行と指標の選択肢
    const valueLabel = new Map(Array.from(sectionValue, ([label, code]) => [code, label] as const));
    const headLabel = new Map(Array.from(sectionHead, ([label, code]) => [code, label] as const));
    const nameCount = new Map<string, number>();
    // 指標の行の階層の行は、選択肢に入れない（科目と同じ名前の行が並ぶので、数えると科目の名前に出どころが付く）
    const choosable = display.filter(({ def }) => !isIndicatorLevel(def.code));
    for (const def of [...choosable.map((d) => d.def), ...hiddenIndicators]) if (hasValue(def.type)) nameCount.set(def.name, (nameCount.get(def.name) ?? 0) + 1);
    /** 同じ名前の行に添える、行の出どころ（科目は科目コード、指標はメジャーの queryName） */
    const sourceOf = (code: string) =>
        code.startsWith(CALC_KEY)
            ? `計算行 ${code.slice(CALC_KEY.length)}`
            : code.startsWith(INDICATOR_KEY)
              ? code.slice(INDICATOR_KEY.length)
              : groupSection.has(code)
                ? `${groupSection.get(code)}の中分類`
                : code;
    const choiceOf = (def: RowDef) => {
        const label = valueLabel.get(def.code) ?? headLabel.get(def.code);
        if (label !== undefined) return { value: SECTION_KEY + label, displayName: label };
        return { value: def.code, displayName: (nameCount.get(def.name) ?? 0) > 1 ? `${def.name}（${sourceOf(def.code)}）` : def.name };
    };
    const emittedLabels = emitted.map((sec) => sec.label);
    const calcChoices: CalcChoices = {
        sections: emitted.map((sec) => ({ value: sectionChoiceValue(sec.label, emittedLabels), displayName: sec.label })),
        refs: [...choosable.filter(({ def }) => hasValue(def.type) && def.type !== "calc").map(({ def }) => def), ...hiddenIndicators].map(choiceOf),
        places: choosable.filter(({ def }) => def.type !== "blank").map(({ def }) => choiceOf(def)),
    };

    const sectionOf = new Map<string, string>();
    for (const section of sectionMap.values()) for (const account of section.accounts) sectionOf.set(account.code, section.label);
    return { rows, display, warnings, traits, calcChoices, attached, following, ...(othersAfter.size > 0 ? { othersAfter } : {}), sectionOf };
}
