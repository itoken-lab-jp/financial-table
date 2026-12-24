/**
 * DataView → 表の中身。描画（App.tsx）はここで決めた文字と色を並べるだけにする。
 *
 * 流れ：data.ts で読む → events.ts でイベントの比較順を決める → rows.ts で行の木を組む（指標の行も置く）→ signs.ts で金額を
 * 借方プラスにそろえる → compute.ts で期間と主・比較の値を出す → ここで文字にする。
 * 組織の欄を入れたら、orgs.ts で組織のブロックを並べ、ブロックごとにその組織より下のファクトで計算する。
 */
import powerbi from "powerbi-visuals-api";
import { AccountNode, HierarchyCell, LayoutPlan, accountTree, accountPlan, compactOrgBoxes, planRows, stack } from "./hierarchy";
import { HierarchyDefaults, hierarchyOptions, readHierarchyOverrides } from "./hierarchySettings";
import { NO_ORG_LABEL, ROOT_FOLD } from "./orgs";
import { hiddenRowsIn, readSegmentRows } from "./segmentRows";
import { DEFAULT_WORDS, Words, fillYear, wordsOf } from "./words";
import { maxOf } from "./shared/minMax";
import { ValueParts, valueParts } from "./valueParts";
import { BAR_COLUMNS, BAR_PLACES, BAR_ROWS, BAR_SCALES, BarKind, BarPlace, BarScale, BarSource, DataBar, placeBars, unitOf } from "./dataBars";

import { resolveUnit } from "./shared/units";
import { SCROLL_STARTS } from "./shared/scrollStart";
import { contrastingText, readableText } from "./shared/color";
import { NEGATIVE_STYLES, TONE_MODES, ZERO_STYLES, toneOf, isPercentFormat, rateFormatOf } from "./shared/numberFormat";
import { Calculator, EventRef } from "./compute";
import {
    ALL_PERIODS_MONTH,
    COLUMN_LIMIT,
    TOTAL_ACCOUNT,
    Fact,
    INDICATOR_KEY,
    INDICATOR_LEVELS,
    InputData,
    ORDER_OF_SECTIONS,
    ORG_SEPARATOR,
    SelectionNodes,
    indicatorLevelCode,
    indicatorOfLevel,
    isIndicatorLevel,
    readInput,
    resolveQuarterInput,
    savedString,
} from "./data";
import { EventModel, fallbackOf, resolveEvents } from "./events";
import {
    AMOUNT_FORMAT,
    AmountUnit,
    EXACT_EXTRA_DECIMALS,
    NOT_AVAILABLE,
    RowFormat,
    SignOptions,
    diffSign,
    formatDiff,
    formatExact,
    formatRate,
    formatRatio,
    formatRowValue,
    parseRowFormat,
} from "./numberFormat";
import {
    FiscalCalendar,
    MonthIndex,
    PeriodChoiceYear,
    PeriodKind,
    PeriodOptions,
    YearLabel,
    fiscalYearName,
    fiscalYearNumber,
    fiscalYearStart,
    monthOf,
    periodChoices,
    periodIdOf,
    tablePeriods,
    withQuarterKeys,
    yearOf,
} from "./periods";
import {
    DEFAULT_ROOT_NAME,
    OrgCell,
    OrgNode,
    buildOrgTree,
    codesByOrg,
    containsOrg,
    emptyAccountRows,
    foldable,
    hiddenRows,
    toggleablePaths,
} from "./orgs";
import { OTHERS_KEY, PickParent, RowPick, UNDER_KEY, applyPicks, isAccountRow, pickParents } from "./picks";
import { RowNumberOverride, overrideKey, ownRow, parentsOf, resolveRowNumbers, rowNumberOverrides, rowNumberTargets } from "./rowNumbers";
import { CalcChoices, CalcRowSpec, DisplayRow, GoodDirection, IndicatorLevel, IndicatorSpec, RowDef, RowModel, RowType, SECTION_KEY, TOTAL_KEY, buildRows, parseSectionChoice } from "./rows";
import { AmountSign, resolveSigns, toDebitPlus } from "./signs";
import { EMPTY_VISUAL_STATE, VisualState, shownSlots, slotsOf } from "./visualState";
import { DEFAULT_THEME, Theme } from "./theme";
import {
    CALC_PROPS,
    CALC_NON_POSITIVE,
    CALC_ROW_SLOTS,
    ROW_NUMBER_PROPS,
    ROW_NUMBER_SLOTS,
    RowNumberSaved,
    CALC_AFTER_RANGE,
    CALC_TABLE_END,
    CALC_TABLE_START,
    CalcSaved,
    DataDrivenFormat,
    DEFAULT_BAD_COLOR,
    DEFAULT_CURRENCY,
    DEFAULT_HEADING_SIZE,
    DEFAULT_GOOD_COLOR,
    DEFAULT_HEAD_BACKGROUND,
    DEFAULT_LINE_COLORS,
    DEFAULT_RATIO_CAP,
    DEFAULT_TEXT_SIZES,
    COMPARE_VIEWS,
    CompareView,
    DEFAULT_COMPARE_VIEW,
    INDICATOR_ALL_EVENTS,
    INDICATOR_MODES,
    IndicatorSetting,
    LATEST,
    LATEST_LABEL,
    LATEST_HEADERS,
    LATEST_YEAR,
    PRIOR_YEAR,
    TOTAL_ROW,
    ROOT_TOTAL,
    UNIT_PLACES,
    TITLE_PLACES,
    ROW_HEIGHTS,
    RowHeight,
    BOLD_KEYS,
    BoldKey,
    BoldMode,
    ColumnPadding,
    COLUMN_PADDINGS,
    VisualFormattingSettingsModel,
    calcProp,
    rowNumberProp,
    dropdownValue,
} from "./settings";

import DataView = powerbi.DataView;

export const LOADING_NOTICE = "残りの行を読み込んでいます…";
/** 月の欄を入れていない表の、1 つだけの期間の列の名前 */
export const ALL_PERIODS_LABEL = "全期間";
/** 指標の値を読む小計の設定を保存して、読み直しを待つあいだの知らせ */
export const INDICATOR_NOTICE = "指標の値を読み込んでいます…";
/** 小計を入れる設定を保存したのに、指標の値（組織 × イベント × 月の小計）が届かないとき */
export const INDICATOR_SUBTOTAL_WARNING =
    "指標の値（セグメント × シナリオ × 月の小計）が届いていない。ビジュアルが小計を入れる設定を保存したが、まだ届かない。作り手が Desktop でレポートを開き直して保存する（閲覧だけの場では設定を保存できない）";
/** 読み込みの上限。期間を絞るなら、表に出す月とその前年同期の月がそろう範囲にする */
export const TRUNCATED_NOTICE =
    "行が多すぎて、すべてを読み込めませんでした。表の合計が小さく出ています。ビジュアルのフィルターで行やセグメントを絞るか、期間を絞るときは表に出す月とその前年同期の月がそろう範囲にしてください";

export type Tone = "good" | "bad" | null;

export interface Cell {
    parts?: ValueParts;
    subParts?: ValueParts;
    text: string;
    /** 差の列の 2 段目（比・率） */
    sub?: string;
    tone: Tone;
    /** データ バー（dataBars.ts。表示しないセルには無い） */
    bar?: DataBar;
    /** ツールチップ：その期間の主・比較・差・比の正確な値（表は表示単位で丸める） */
    tooltip?: TooltipItem[];
}

/** ツールチップの 1 行（Power BI の VisualTooltipDataItem と同じ形） */
export interface TooltipItem {
    displayName: string;
    value: string;
}

/** 列の種類：主、比較の値、差・比・率（見せ方は view） */
export type ValueColumnKind = "main" | "compare" | "diff";

export interface ValueColumn {
    periodKey: string;
    periodKind: PeriodKind;
    kind: ValueColumnKind;
    /** 比較の列のシナリオと見せ方と、列 1〜3 のどれか（0 始まり）。主の列には無い */
    compare?: string;
    view?: CompareView;
    slot?: number;
    /** 期間の名前（年月つき。見る人の「この期間だけ」の比較対象の保存に使う） */
    periodName?: string;
    header: string;
    /** 見出しの 2 行目（差の列は「修正予算比」など、セルの下の段の名前） */
    sub: string;
    /** 見出しの月ごとのイベント（4〜5月=実績 / 6月=見通し）。最新見込みの主・落とした比較のときだけ */
    title?: string;
    /** 同じ内訳をツールチップの行にしたもの（4〜5月 → 実績） */
    tooltip?: TooltipItem[];
}

/** 囲みの帯の 1 本。level は集計先の行の深さ、head はその集計先の行そのもの */
export interface Band {
    level: number;
    head: boolean;
    first: boolean;
    last: boolean;
    /** すぐ上の行がこのまとまりの集計先（上囲みで塗った行の真下） */
    afterHead: boolean;
}

/** 表の上の、見る人が主を選ぶメニューと、比較の列の ▾ の選択肢 */
export interface EventMenu {
    main: string;
    /**
     * 作り手が書式ペインで決めた主（保存値のまま。決めていなければ null）。見る人の選択と一緒に保存し、作り手が決め直したら選択を捨てる。
     * データで決まる既定（最新見込み・比較順の一番小さいイベント）は入れない（データが変わっただけで見る人の選択を捨てないため）
     */
    mainBase: string | null;
    mainItems: Array<{ value: string; label: string }>;
    /** シナリオの選択肢（今の主に合わせる。主と同じイベント・表の年度にデータの無いイベントは入れない） */
    compareItems: Array<{ value: string; label: string }>;
    /** 全期間の列 1〜3（まだ選んでいなければ既定の 1 列）と、まだ選んでいないときの既定のシナリオと見せ方（chooseCompare に渡す） */
    compares: { all: SlotView[]; fallback: string; view: CompareView };
}

/** ダイアログに出す比較の列 1 つ：シナリオ（null は「なし」）、見せ方、今選べるか（主と同じ・表の年度にデータが無ければ false）、名前 */
export interface SlotView {
    compare: string | null;
    view: CompareView;
    available: boolean;
    label: string;
}

export interface PeriodHeader {
    key: string;
    label: string;
    kind: PeriodKind;
    span: number;
    /** 期間の月（見出しを押したときに絞る月） */
    months: MonthIndex[];
    /** この期間の列 1〜3 と、この期間だけの列を持っているか（「全期間と同じ」なら false） */
    slots: SlotView[];
    own: boolean;
}

/** 行を押したときに絞るもの：科目（区分・中分類の行はその科目すべて）と組織の道筋（組織のブロックの中なら）。指標の行は科目が空（組織・月だけで絞る） */
export interface RowSelect {
    codes: string[];
    org: string | null;
    /** 「うち」の行（見る人が小計をうちにした行）：選ぶと、絞る科目がこの行の科目に入る行（中の科目）も明るく残す */
    covers?: boolean;
}

export interface TableRow {
    aggregatePosition?: "top" | "bottom";
    hierarchyCells?: HierarchyCell[];
    nameColumn?: number;
    nameSpan?: number;
    /** 表の中で 1 つに決まるキー（組織のブロックごとに同じ行が並ぶので、組織の道筋とコード） */
    key: string;
    code: string;
    name: string;
    /** 単位を行の名前の横に置くときの単位（（百万円）（台））。名前のあとに小さく薄く出す */
    unit?: string;
    /** 行別の数値書式の「右上の見出し」（この行が一番上の段にある表の右上に、自動の単位の代わりに出す） */
    unitCaption?: string;
    /** 数字の書き方：amount は表の単位で割る金額、own は書式の字を数字に付ける行（台・人。ownUnit がその字）、other は率など */
    measure?: { kind: "amount" | "own" | "other"; ownUnit?: string };
    type: RowType;
    /** 途中の段階の行（後の段階が続く。上の線は小計の線） */
    continued?: boolean;
    depth: number;
    /** 左の帯（外側から） */
    bands: Band[];
    cells: Cell[];
    /** 開き閉じできる行（区分・中分類の小計・見出し）なら、開いているか。できない行は undefined */
    open?: boolean;
    /** 開き閉じを覚える名前（セグメントのブロックがあればブロックの道筋とコード、無ければコード） */
    fold?: string;
    /** 開いているときの印を上向き（▴）にするか：小計を下に置く表（集計の行が中身の下にある） */
    toggleAbove?: boolean;
    /** この行から始まる、左の組織の列のセル（組織の欄を入れたときだけ） */
    orgCells?: OrgCell[];
    /** 押したときに絞るもの。見出しだけの行・空行は undefined（選べない）。指標・指標だけを引く計算行は codes が空 */
    select?: RowSelect;
    /** 組織のブロックの道筋（組織を選んだときに薄くするかを決める。組織の欄が無い・全社は null） */
    orgPath?: string | null;
    /** 行の名前と数字の太字（行別の書式で選んだ計算行・指標の行）。true は太字、false は太字にしない、無ければ表の決まり */
    bold?: boolean;
}

export interface ViewModel {
    layout?: LayoutPlan;
    /** 入れるべきフィールドが足りないときの案内。空なら表を出す */
    landing: string[];
    title: string;
    /** 表の年度（期首の月の「年-月」）。呼び方を変えても変わらない */
    yearKey: string;
    unitCaption: string;
    mainLabel: string;
    /** 全期間の 1 本目の比較対象の名前（無ければ空） */
    compareLabel: string;
    periods: PeriodHeader[];
    columns: ValueColumn[];
    rows: TableRow[];
    /**
     * 見せる科目を選ぶダイアログ：科目を選べる区分・中分類と、見る人の今の選択。選べる親が無ければ null（ボタンを出さない）
     */
    picks: { parents: PickParent[]; current: RowPick[] } | null;
    /**
     * 期間を選ぶダイアログ：データのある年度ごとの列の候補、今出している列（名前）と合計の列、見る人が選んでいるか、
     * 今の書式ペインの期間の設定（見る人の選択と組にする）。データが無ければ null
     */
    periodPicker: { years: PeriodChoiceYear[]; current: string[]; total: boolean; picked: boolean; base: string } | null;
    /** 見る人が行を開き閉じしたときに書く並び：行を既定で閉じる表（組織のブロックがある）は開いた行、既定で開く表は閉じた行 */
    rowStateKey: "openRows" | "closedRows";
    /** 左の組織の列の見出し（組織の段の名前）。組織の欄を入れていなければ空 */
    orgColumns: string[];
    /** 選択 ID を作る節点（visual.ts が使う） */
    selectionNodes: SelectionNodes | null;
    /**
     * すべて開く・すべて閉じる：開き閉じできる組織の道筋と行のコード、押したときに保存する値（開いた組織・既定から切り替えた行）。
     * どちらも無ければ null（ボタンを出さない）
     */
    folds: {
        orgs: string[];
        rows: string[];
        openAll: Partial<VisualState>;
        closeAll: Partial<VisualState>;
    } | null;
    warnings: string[];
    notice: string | null;
    truncated: boolean;
    format: DataDrivenFormat;
    menu: EventMenu | null;
    /** 列がはみ出すときの最初の位置（start・end） */
    scrollStart: string;
    /** マウスを乗せたとき「画像としてコピー」のボタンを出すか（書式ペインの「表示」） */
    copyButton: boolean;
    style: TableStyle;
    /** 2 段の比較のセルがあるか（あれば 1 段の行も 2 段の高さにそろえる） */
    twoLines: boolean;
    /** 行の名前の列を出さないか：科目の欄を入れない表（合計の 1 行）で、合計行を「非表示」にしたとき */
    hideNames?: boolean;
    /**
     * 指標の欄にメジャーがあるのに、組織 × イベント × 月の小計（科目の最初の段の小計）が届いていないときの、その段の欄（queryName）と、
     * 小計を入れる設定がもう保存されているか。届いていれば null。visual.ts が設定を保存して読み直す（保存してもまだ届かなければ知らせる）。
     * levels は、行の階層を出す指標があるのに小計が届いていない、科目の 2 段目から下の段の欄（無ければ省く）
     */
    indicatorSubtotals: { queryName: string; enabled: boolean; levels?: string[] } | null;
    /** 行の階層を出す指標が無くなったのに、小計を入れる設定が残っている科目の 2 段目から下の段の欄（visual.ts が切る。無ければ省く） */
    indicatorSubtotalsOff?: string[];
}

/** 書式の保存値を生で読む（データ次第の選択肢は、populate の時点では items に無いので value に入らない） */
function savedText(dataView: DataView | undefined, object: string, property: string): string | null {
    return savedString(dataView?.metadata?.objects?.[object]?.[property]);
}

/** 行別の数値書式の枠（書式ペイン）の保存値を生で読む。対象の選択肢はデータ次第なので、populate では値が入らない */
export function readRowNumbersSaved(dataView: DataView | undefined): RowNumberSaved[] {
    return Array.from(
        { length: ROW_NUMBER_SLOTS },
        (_, i) => Object.fromEntries(ROW_NUMBER_PROPS.map((prop) => [prop, savedText(dataView, "rowNumbers", rowNumberProp(prop, i + 1)) ?? ""])) as RowNumberSaved
    );
}

/** 計算行（書式ペイン）の保存値を生で読む。置く場所・分子・分母の選択肢はデータ次第なので、populate では値が入らない */
export function readCalcSaved(dataView: DataView | undefined): CalcSaved[] {
    return Array.from(
        { length: CALC_ROW_SLOTS },
        (_, i) => Object.fromEntries(CALC_PROPS.map((prop) => [prop, savedText(dataView, "calcRows", calcProp(prop, i + 1)) ?? ""])) as CalcSaved
    );
}

/**
 * 指標のメジャーごとの設定（書式ペインの保存値。無ければ既定：表の最後の後ろ・合計・金額・色を付けない）。
 * 横持ち（金額にメジャーを 2 本以上）では、指標の値のイベントを書式ペインで選ぶ（既定は比較順の一番大きいメジャー）
 */
export function indicatorSettings(input: InputData, eventModel: EventModel): IndicatorSetting[] {
    const horizontal = input.eventSource === "measures";
    const measures = eventModel.events.filter((e) => e.measure).map((e) => ({ value: e.measure!.queryName, displayName: e.name }));
    const strongest = eventModel.events.find((e) => e.name === (eventModel.latest[0] ?? eventModel.events.at(-1)?.name))?.measure?.queryName ?? measures.at(-1)?.value ?? "";
    return input.indicators.map((indicator) => {
        const saved = indicator.saved;
        const event = saved.event === INDICATOR_ALL_EVENTS || measures.some((m) => m.value === saved.event) ? saved.event : strongest;
        return {
            name: indicator.name,
            queryName: indicator.queryName,
            code: indicator.code,
            after: saved.after || CALC_TABLE_END,
            placement: saved.placement === INDICATOR_MODES.under || saved.placement === INDICATOR_MODES.hidden ? saved.placement : INDICATOR_MODES.after,
            aggregation: saved.aggregation === "stock" ? "stock" : "flow",
            format: saved.format ?? "",
            measureFormat: indicator.formatString,
            good: saved.good === "up" || saved.good === "down" ? saved.good : "neutral",
            bold: saved.bold === "on" ? "on" : "off",
            rowLevels: saved[INDICATOR_LEVELS.property] === INDICATOR_LEVELS.on ? INDICATOR_LEVELS.on : INDICATOR_LEVELS.off,
            event: horizontal ? event : null,
            eventChoices: horizontal ? measures : [],
        };
    });
}

/** 行の階層を出す指標か（行の後ろに置いた指標だけ） */
const levelsOn = (s: IndicatorSetting) => s.rowLevels === INDICATOR_LEVELS.on && s.placement === INDICATOR_MODES.after;

/**
 * 指標の行の下に出す「行」の階層の節（指標の行のコード → その指標の値のある節）。並びは、行は表の行の並び、表に無い行（金額の無い行）と
 * 区分・中分類は届いた順で後ろ（区分・中分類は rows.ts で中の行の一番小さい並びになる）。値を読んでいない指標（書式ペインで出すにしたばかりで、
 * 続きの読み込みを足し合わせた受け取り）は入れない
 */
export function indicatorLevels(input: InputData, settings: IndicatorSetting[]): Map<string, IndicatorLevel[]> {
    const result = new Map<string, IndicatorLevel[]>();
    const on = settings.filter((s) => levelsOn(s) && input.indicatorLevelsRead.includes(s.code));
    if (on.length === 0 || input.indicatorNodes.size === 0) return result;
    const valued = new Set(input.indicatorFacts.map((f) => f.code));
    const after = input.accounts.size;
    for (const s of on) {
        const levels: IndicatorLevel[] = [];
        for (const node of input.indicatorNodes.values()) {
            const code = indicatorLevelCode(s.code, node.id);
            if (!valued.has(code)) continue;
            const order = node.account !== null ? (input.accounts.get(node.account)?.order ?? null) : null;
            levels.push({ code, trail: node.trail, account: node.account, order: order ?? after + node.seen });
        }
        if (levels.length > 0) result.set(s.code, levels);
    }
    return result;
}

/** 指標の設定から、行を組む指定を作る（置く場所の「表の最後」「表の最初」は null。最初は atStart）。levels は行の階層の節（indicatorLevels） */
export function indicatorSpecs(settings: IndicatorSetting[], warn: (message: string) => void = () => {}, levels?: Map<string, IndicatorLevel[]>): IndicatorSpec[] {
    return settings.map((s) => ({
        ...(levels?.has(s.code) ? { levels: levels.get(s.code)! } : {}),
        code: s.code,
        name: s.name,
        target: s.after === CALC_TABLE_END || s.after === CALC_TABLE_START ? null : s.after,
        atStart: s.after === CALC_TABLE_START,
        mode: s.placement === INDICATOR_MODES.under ? "under" : s.placement === INDICATOR_MODES.hidden ? "hidden" : "after",
        aggregation: s.aggregation === "stock" ? "stock" : "flow",
        format: indicatorFormat(s.format, s.name, warn, s.measureFormat),
        good: s.good === "up" ? 1 : s.good === "down" ? -1 : 0,
        // 片側だけ空の月は、その組織にデータがあれば 0 とみなして差を出す（値の行と同じ。欄は置かない、2026-11-06 ユーザー）
        ...(s.placement !== INDICATOR_MODES.hidden ? { blankZero: true } : {}),
    }));
}

/**
 * 指標の値。横持ち（イベントが "" で届く）は、書式ペインのメジャーごとのイベントに割り当てる（すべてのイベントなら、どのイベントにも
 * 同じ値）。縦持ちはイベントの列で分かれて届いたまま
 */
export function indicatorFacts(input: InputData, settings: IndicatorSetting[], eventModel: EventModel): Fact[] {
    const eventNames = eventModel.events.map((e) => e.name);
    const assigned = new Map<string, string[]>();
    for (const s of settings) {
        if (s.event === null) continue;
        const name = eventModel.events.find((e) => e.measure?.queryName === s.event)?.name;
        assigned.set(s.code, s.event === INDICATOR_ALL_EVENTS ? eventNames : name !== undefined ? [name] : []);
    }
    // 行の階層の値は、親の指標のイベントに割り当てる
    return input.indicatorFacts.flatMap((f) => (f.event !== "" ? [f] : (assigned.get(indicatorOfLevel(f.code)) ?? []).map((event) => ({ ...f, event }))));
}

/**
 * 指標の書式：「金額」は金額（表示単位で割る）。字の無い形（#,0）も数として出す（表示単位で割らない）。0.0% は比率。
 * 空は、メジャーの書式が % の率なら、その率（行の書式の欄に同じ書式を書いたときと同じ見え方。表示単位で割らず、差は pt）。
 * ほかは金額（2026-10-24）
 */
function indicatorFormat(text: string, name: string, warn: (message: string) => void, measureFormat?: string): RowFormat {
    const trimmed = text.trim();
    if (trimmed === "") return measureRateFormat(measureFormat) ?? AMOUNT_FORMAT;
    if (trimmed === "値" || trimmed === "金額") return AMOUNT_FORMAT;
    const parsed = parseRowFormat(text);
    if (parsed.ok) return parsed.format.kind === "amount" ? { ...parsed.format, kind: "number" } : parsed.format;
    warn(`指標「${name}」の書式「${text}」が読めない。値の欄と同じ書式で出した`);
    return AMOUNT_FORMAT;
}

/**
 * メジャーの書式が % の率（0.0%・0.0"%"・P2 など。Power BI の書式と同じ読み方の rateFormatOf）なら、その比率の行の書式。そうでなければ null。
 * ‰ の書式は、比率の行が % しか書けないので扱わない（今までどおり金額）
 */
function measureRateFormat(measureFormat: string | undefined): RowFormat | null {
    const rate = rateFormatOf(measureFormat);
    if (!rate || rate.mark.trim() !== "%") return null;
    const parsed = parseRowFormat(measureFormat!);
    if (parsed.ok && parsed.format.kind === "percent") return parsed.format;
    // 標準の書式（P2）など、行の書式の読み方で読めない率は、桁と倍率だけ
    return { kind: "percent", decimals: rate.digits, prefix: "", suffix: "", grouping: false, ...(rate.scale === 1 ? { scale: 1 } : {}) };
}

/** 計算行の開始・終了の保存値を、区分の名前（from・after）と選んだときの区分の並び（fromSequence・afterSequence）に分ける */
function sectionPick<K extends "from" | "after">(key: K, value: string | null) {
    const { label, sequence } = value === null ? { label: null, sequence: null } : parseSectionChoice(value);
    return { [key]: label, [`${key}Sequence`]: sequence } as Record<K, string | null> & Record<`${K}Sequence`, string[] | null>;
}

/**
 * 計算行の挿入位置（place）の保存値。空・「終了位置の後ろ」は undefined（終了位置の区分の後ろ。割り算は前の版の挿入位置 after）。
 * 区分は選んだときの区分の並びを添えた値（§sec:区分§seq:[…]）
 */
function calcPlace(value: string): CalcRowSpec["place"] {
    if (value === "" || value === CALC_AFTER_RANGE) return undefined;
    if (value === CALC_TABLE_START) return { target: null, atStart: true, sequence: null };
    if (value === CALC_TABLE_END) return { target: null, atStart: false, sequence: null };
    if (value.startsWith(SECTION_KEY)) {
        const { label, sequence } = parseSectionChoice(value.slice(SECTION_KEY.length));
        return { target: SECTION_KEY + label, atStart: false, sequence };
    }
    return { target: value, atStart: false, sequence: null };
}

/** 書式ペインの計算行の保存値から、行を組む指定を作る（種類が「使わない」の行は入れない） */
export function calcSpecs(saved: CalcSaved[]): CalcRowSpec[] {
    return saved.flatMap((s, i): CalcRowSpec[] =>
        s.kind === "subtotal" || s.kind === "ratio"
            ? [
                  {
                      slot: i + 1,
                      kind: s.kind,
                      // 名前が空でも仮の名前で出す（適用先・数値の対象の一覧と同じ名前。通し確認の 11、2026-10-17 ユーザー）
                      name: s.name.trim() || `計算行 ${i + 1}`,
                      // 開始・終了は区分の名前と選んだときの区分の並び（区分が表から消えたときに並びで範囲を決める。rows.ts の emitCalc）
                      ...sectionPick("from", s.from === "" || s.from === CALC_TABLE_START ? null : s.from),
                      ...sectionPick("after", s.after === "" || s.after === CALC_TABLE_END ? null : s.after),
                      ...(calcPlace(s.place ?? "") ? { place: calcPlace(s.place ?? "") } : {}),
                      numerator: s.numerator || null,
                      denominator: s.denominator || null,
                      format: s.format.trim() || null,
                      good: s.good === "down" ? -1 : s.good === "neutral" ? 0 : 1,
                      ...(s.kind === "ratio" && (s.nonPositive === CALC_NON_POSITIVE.blank || s.nonPositive === CALC_NON_POSITIVE.both) ? { positiveDenominator: true } : {}),
                      ...(s.kind === "ratio" && s.nonPositive === CALC_NON_POSITIVE.both ? { positiveNumerator: true } : {}),
                  },
              ]
            : []
    );
}

const yearKey = (start: MonthIndex) => `${yearOf(start)}-${String(monthOf(start)).padStart(2, "0")}`;

function landingMessages(input: InputData): string[] {
    const missing: string[] = [];
    // 科目は無くてもよい（値をすべて足した「合計」の 1 行）。区分・貸方フラグも任意（向きが分からなければ届いた値のまま足す）
    if (!input.has.amount) missing.push("値");
    return missing;
}

/**
 * 表を組む。input は続きの読み込みを足し合わせた受け取り（visual.ts）。無ければ dataView から読む（1 回分で読み切れるとき・テスト）
 */
export function transform(
    dataView: DataView | undefined,
    settings: VisualFormattingSettingsModel,
    viewer: VisualState = EMPTY_VISUAL_STATE,
    given?: InputData,
    theme: Theme = DEFAULT_THEME
): ViewModel {
    const fiscalStartMonth = Number(dropdownValue(settings.periods.fiscalStartMonth, "4")) || 4;
    const yearLabel: YearLabel = dropdownValue(settings.table.yearLabel, "start") === "end" ? "end" : "start";
    // 四半期だけの値（2026-Q1）は、期首の月と年度の表記で四半期の値のキーに直す（compute.ts・periods.ts）
    const input = resolveQuarterInput(given ?? readInput(dataView), { startMonth: fiscalStartMonth, yearLabel });
    const style = styleOf(settings, theme);
    const ratioCap = ratioCapOf(settings);
    const ratioPositive = settings.numbers.ratioPositive.value === true;
    const nonPositiveText = settings.numbers.nonPositiveText.value ?? "";
    const unitByName = style.unitPlace === UNIT_PLACES.name;
    // 単位を数字のあとに置く（1,234百万円）。表の上には出さない
    const unitInCell = style.unitPlace === UNIT_PLACES.cell;
    const empty = (landing: string[]): ViewModel => ({
        landing,
        title: "",
        yearKey: "",
        unitCaption: "",
        mainLabel: "",
        compareLabel: "",
        periods: [],
        columns: [],
        rows: [],
        orgColumns: [],
        selectionNodes: null,
        folds: null,
        rowStateKey: "closedRows",
        picks: null,
        periodPicker: null,
        warnings: [],
        notice: null,
        truncated: input.truncated,
        format: {
            mainItems: [],
            main: "",
            measureSettings: [],
            years: [],
            fiscalYear: LATEST_YEAR,
            calcChoices: { sections: [], refs: [], places: [] },
            calcSaved: readCalcSaved(dataView),
            indicatorSettings: [],
        },
        menu: null,
        scrollStart: SCROLL_STARTS.start,
        copyButton: false,
        style,
        twoLines: false,
        indicatorSubtotals: null,
    });

    const missing = landingMessages(input);
    if (missing.length > 0) return empty(missing);

    const warnings: string[] = [];
    if (input.dropped.unreadableMonth > 0) {
        // 年だけが届くのは、日付の階層（年・四半期・月・日）のまま入れたとき
        const yearsOnly = input.dropped.unreadableMonthSamples.every((s) => /^\d{4}$/.test(s));
        const hint = yearsOnly ? "日付の階層ではなく、日付の列（または月の列）を入れる" : "日付か 2025-04 の形の列を入れる";
        warnings.push(`月が読めない行が ${input.dropped.unreadableMonth} 行あり、表に入れていない（${input.dropped.unreadableMonthSamples.join("・")}）。${hint}`);
    }
    if (input.columnsCut) {
        // 列（月の値）には続きの読み込みが無く、60 で切られる（5 年分の月）。日付の列を日ごとに入れると、60 日で届く
        warnings.push(`月の列の値が ${COLUMN_LIMIT.toLocaleString()} に届いたので、それより後の期間が届いていないおそれがある。月の列は ${COLUMN_LIMIT} まで（月ごとなら 5 年分）。日付の列なら年月の列を入れるか、ビジュアルのフィルターで期間を絞る`);
    }
    if (input.dropped.notNumber > 0) warnings.push(`値の欄に数でない値が ${input.dropped.notNumber} 個あり、表に入れていない。値のメジャーは FORMAT などで文字にしない`);
    if (input.dropped.indicatorNotNumber > 0) {
        warnings.push(`指標のメジャーが数でない値を ${input.dropped.indicatorNotNumber} 個返したので、表に入れていない。指標のメジャーは FORMAT などで文字にしない`);
    }
    // 指標の値が科目の葉にだけ届き、組織 × イベント × 月の小計では空：メジャーが科目の段でだけ値を返している（表は小計を読むので空欄になる）
    if (input.indicatorLevel.subtotals) {
        for (const indicator of input.indicators) {
            if (input.indicatorPresence.leaf.has(indicator.code) && !input.indicatorPresence.subtotal.has(indicator.code)) {
                warnings.push(
                    `指標「${indicator.name}」の値が、行の欄を外した値（セグメント × シナリオ × 月）では空。表は行の欄を外した値を読むので空欄になる。メジャーが行の段でだけ値を返していないか確かめる（ISINSCOPE の条件が逆など）`
                );
            }
        }
    }
    if (input.dropped.noAccount > 0) warnings.push(`名前の空の行が ${input.dropped.noAccount} 行あり、表に入れていない`);
    if (input.orderGuessed.length > 0) {
        const places = input.orderGuessed.map((label) => (label === ORDER_OF_SECTIONS ? "区分どうし" : `区分「${label === "" ? "（区分なし）" : label}」`));
        warnings.push(
            `セグメント・シナリオごとに行の顔ぶれが違い、届いた順だけでは並びが決めきれない（${places.slice(0, 3).join("・")}${places.length > 3 ? " ほか" : ""}）。行の並びの数値を「行の順序」の欄に入れる`
        );
    }
    if (input.orderOverridden.length > 0) {
        const places = input.orderOverridden.map((label) => `区分「${label === "" ? "（区分なし）" : label}」`);
        warnings.push(
            `${places.slice(0, 3).join("・")}${places.length > 3 ? " ほか" : ""}の行の並びが、「行の順序」の欄と届いた順（モデルの並べ替え）で違う。「行の順序」の欄の順で並べた`
        );
    }
    if (input.dropped.noEvent > 0) warnings.push(`シナリオの空の行が ${input.dropped.noEvent} 行あり、表に入れていない`);
    if (input.duplicateMeasures.length > 0) {
        warnings.push(`値の欄に同じ名前のメジャーが 2 本以上ある（${input.duplicateMeasures.slice(0, 3).join("・")}）。1 つのシナリオとして足した。ビジュアルの欄で名前を変える`);
    }
    for (const code of input.conflicts.slice(0, 5)) warnings.push(`コード「${code}」の定義が行によって違う。最初の行の定義を使った`);

    // イベント：比較順で並べる（events.ts）。種類（実績・見通し・計画）は持たない
    const eventModel = resolveEvents(input);
    warnings.push(...eventModel.warnings);
    const { latest } = eventModel;
    // 最新見込みの見出しの決まり（書式の「最新見込みの見出し」）
    // 用語（書式ペインの「用語」カード）。空なら既定の字
    const words = wordsOf((key) => settings.words[key].value);
    const latestRule = latestHeaderRuleOf(settings, latest, words);
    const eventNames = eventModel.events.map((e) => e.name);

    // 指標：書式ペインのメジャーごとの設定。横持ちは、指標の値を書式ペインで選んだイベントに割り当てる
    const indicatorSaved = indicatorSettings(input, eventModel);
    const indicators = indicatorFacts(input, indicatorSaved, eventModel);
    // 太字にした指標の行（後ろに置いた指標だけ。うちは親の行と同じ見せ方）
    const boldRows = new Set(indicatorSaved.filter((s) => s.bold === "on" && s.placement === INDICATOR_MODES.after).map((s) => s.code));
    // 指標の値は組織 × イベント × 月の小計で読む。小計が届いていなければ visual.ts が小計を入れる設定を保存する
    // 行の階層を出す指標があれば、科目の 2 段目から下の段の小計（区分ごと・中分類ごとの値）も要る。無ければ、残っている設定を切る（データ量を戻す）
    const wantLevels = indicatorSaved.some(levelsOn) && input.facts.length > 0;
    const missingLevels = wantLevels ? input.indicatorLevel.levels.filter((level) => !level.subtotals && level.queryName !== "") : [];
    const missingTotal = input.indicators.length > 0 && input.facts.length > 0 && !input.indicatorLevel.subtotals;
    const indicatorSubtotals =
        (missingTotal || missingLevels.length > 0) && input.indicatorLevel.queryName !== null
            ? {
                  queryName: input.indicatorLevel.queryName,
                  enabled: (!missingTotal || input.indicatorLevel.enabled) && missingLevels.every((level) => level.enabled),
                  ...(missingLevels.length > 0 ? { levels: missingLevels.map((level) => level.queryName) } : {}),
              }
            : null;
    const subtotalsOff = wantLevels || input.facts.length === 0 ? [] : input.indicatorLevel.levels.filter((level) => level.enabled && level.queryName !== "").map((level) => level.queryName);
    // 書式ペインで行の階層を出すにしたが、まだ値を読んでいない指標（続きの読み込みを足し合わせた受け取りは、書式の変更では読み直さない）
    for (const s of indicatorSaved) {
        if (levelsOn(s) && !input.indicatorLevelsRead.includes(s.code) && input.has.accountLevels + Number(input.has.code) > 0) {
            warnings.push(`指標「${s.name}」の行の階層は、データを読み直すと出る（フィルターを変えるか、レポートを開き直す）`);
        }
    }

    // 区分の向きの多数は金額で見る（科目の金額の絶対値の和）
    const magnitude = new Map<string, number>();
    for (const fact of input.facts) magnitude.set(fact.code, (magnitude.get(fact.code) ?? 0) + Math.abs(fact.value));
    // 計算行：書式ペインで足す小計と比率
    const calcSaved = readCalcSaved(dataView);
    const built = buildRows(input.accounts, {
        magnitude: (code) => magnitude.get(code) ?? 0,
        position: dropdownValue(settings.rows.accountTotal, "bottom") === "top" ? "above" : "below",
        calcRows: calcSpecs(calcSaved),
        indicators: indicatorSpecs(indicatorSaved, (message) => warnings.push(message), indicatorLevels(input, indicatorSaved)),
        sectionMaster: input.has.sectionMaster,
        flags: { credit: input.has.creditFlag, balance: input.has.balanceFlag },
        // 根の合計行：自動は、科目の段が 1 つ以下（科目名だけ・科目なし）なら出す
        totalRow: ((mode) => (mode === TOTAL_ROW.auto ? input.has.accountLevels <= 1 : mode === TOTAL_ROW.on))(dropdownValue(settings.rows.totalRow, TOTAL_ROW.auto)),
        totalName: settings.rows.totalName.value.trim(),
    });
    warnings.push(...built.warnings);
    // 見る人が選んだ科目だけを出し、残りを「その他」かうちにする。表示の並びだけを組み直し、合計は変えない
    const model = applyPicks(built, viewer.picks);
    const pickChoices = pickParents(built);
    const allFacts = indicators.length > 0 ? [...input.facts, ...indicators] : input.facts;
    // 最新見込みを出すのは、比較順のあるイベントが 2 つ以上あるとき。イベントの列と金額のメジャー 2 本以上を一緒に入れたときは、
    // イベントが「実績・数量」のようにメジャーと組になるので出さない
    // 月の欄が無い表は、月ごとにシナリオを切り替えられないので出さない（全期間の値どうしを比べる）
    const latestAvailable = latest.length >= 2 && !(input.eventSource === "column" && input.measureCount > 1) && input.has.period;
    // 主の選択肢：最新見込みと、比較順のあるイベント（比較順の無いイベントは比較にだけ使う）。個々のイベントは落とさず、無い月は空欄
    const mainValues = latestAvailable ? [LATEST, ...eventModel.mainEvents] : eventModel.mainEvents;
    const validMain = (value: string | null): value is string => value !== null && mainValues.includes(value);
    // 作り手の既定（書式ペイン）。無ければ、出せれば最新見込み、出せなければ比較順の一番大きいイベント（系列があれば最初の系列）
    const savedMain = savedText(dataView, "comparison", "main");
    const authorMain = validMain(savedMain) ? savedMain : latestAvailable ? LATEST : (eventModel.strongest ?? mainValues[0] ?? "");
    // 見る人の選択（表の上のメニュー）。選んだときに作り手が書式ペインで決めていた値が、今も同じときだけ効く
    const main = viewer.main !== null && viewer.mainBase === savedMain && validMain(viewer.main) ? viewer.main : authorMain;
    // 値を取る側：イベントの候補の並び（組織 × まとまり × 月ごとに、データのある最初の候補を使う）
    const mainRef: EventRef = { events: main === LATEST ? latest : [main], shift: 0 };

    const calendar: FiscalCalendar = { startMonth: fiscalStartMonth, yearLabel, words };
    // 符号の持ち方：表全体の設定（数値のカード）。自動はシナリオごとに見分けて借方プラスにそろえる（2.0 でシナリオ・メジャーごとの設定はやめた）
    const tableSign = dropdownValue(settings.numbers.amountSign, "auto") as AmountSign;
    const signs = resolveSigns(allFacts, model.traits, eventNames, () => tableSign);
    warnings.push(...signs.warnings);
    const debitFacts = toDebitPlus(allFacts, model.traits, signs.signs);
    const calc = new Calculator(model, debitFacts);
    // 月の欄が無い表：値はすべて 1 つの月（全期間）。年度・四半期・前年同期・期間の選択は出さない
    const noPeriods = !input.has.period;
    const starts = noPeriods ? [] : Array.from(new Set(calc.months().map((m) => fiscalYearStart(m, calendar)))).sort((a, b) => b - a);
    const years = starts.map((start) => ({ value: yearKey(start), displayName: fiscalYearName(start, calendar) }));
    const savedYear = savedText(dataView, "periods", "fiscalYear");
    // 年度の既定と累計の終わりの月：比較順の一番大きいイベント（系列があれば、主と同じ系列の中で）に値のある最後の月。
    // 比較順が無ければ主の最後の月
    const seriesOf = (name: string) => eventModel.events.find((e) => e.name === name)?.series?.name;
    const strongest = latest.find((e) => seriesOf(e) === seriesOf(main));
    const lastStrong = (strongest !== undefined ? calc.lastMonth({ events: [strongest], shift: 0 }) : null) ?? calc.lastMonth(mainRef);
    const selectedStart =
        starts.find((s) => savedYear !== null && savedYear !== LATEST_YEAR && yearKey(s) === savedYear) ??
        (lastStrong !== null ? fiscalYearStart(lastStrong, calendar) : starts[0]);
    const fiscalYear = savedYear && years.some((y) => y.value === savedYear) ? savedYear : LATEST_YEAR;

    // 比較の選択肢：最新見込み（主でなければ）と、表の年度に数字のあるイベント（主のほか）と前年同期。
    // 実績のように主と同じになる月があるイベントも選べる（差が 0 の月が混ざるだけ）。
    // 系列（イベントの列と金額のメジャー 2 本以上）があれば、主と同じ系列のイベントだけ（数量を金額と比べない）
    // 表の期間：書式ペインの年度と出す列、見る人が選んでいればその列（年度をまたげる）。選んだときの書式ペインの期間の設定が
    // 今も同じときだけ効く（主・比較と同じ）
    const authorPeriods: PeriodOptions = {
        showMonths: settings.periods.showMonths.value,
        showQuarters: settings.periods.showQuarters.value,
        showHalves: settings.periods.showHalves.value,
        showYear: settings.periods.showYear.value,
        showYtd: settings.periods.showYtd.value,
    };
    // 組にするのは書式ペインの保存値（年度は「最新」のまま）。解いた年度で組にすると、スライサーやほかのビジュアルの絞り込みで年度が
    // 動いただけで見る人の選択が捨てられた。見る人の選択は年月で持つので、データが次の年度に進んでも選んだ期間のまま
    const periodBase = JSON.stringify([savedYear ?? "", calendar.startMonth, ...Object.values(authorPeriods)]);
    const periodPick = viewer.periods !== null && viewer.periods.base === periodBase ? viewer.periods : null;
    const table = noPeriods
        ? { columns: [{ key: "all", kind: "sum" as const, label: words.allPeriods, months: [ALL_PERIODS_MONTH] }], starts: [], title: "", fromPick: false }
        : selectedStart === undefined
          ? null
          : tablePeriods(starts, selectedStart, authorPeriods, lastStrong, calendar, periodPick);
    // 表に出す年度の月（比較の候補と表示単位）。年度をまたげば、どちらの年度も
    const yearMonths = noPeriods ? [ALL_PERIODS_MONTH] : (table?.starts ?? []).flatMap((start) => Array.from({ length: 12 }, (_, i) => start + i));
    const inYear = new Set(eventNames.filter((e) => calc.hasData(e, yearMonths)));
    // 書式ペインの選択肢と比較の既定は、書式ペインの年度で決める（見る人が年度をまたいでも、既定の相手や作り手の選択肢を変えない）
    const authorMonths = noPeriods ? [ALL_PERIODS_MONTH] : selectedStart === undefined ? [] : Array.from({ length: 12 }, (_, i) => selectedStart + i);
    const authorInYear = new Set(eventNames.filter((e) => calc.hasData(e, authorMonths)));
    const compareValues = (against: string, pool: Set<string> = inYear) => [
        ...(latestAvailable && against !== LATEST ? [LATEST] : []),
        ...eventNames.filter((e) => e !== against && pool.has(e) && seriesOf(e) === seriesOf(against)),
        ...(noPeriods ? [] : [PRIOR_YEAR]),
    ];
    const validCompare = (value: string | null, against: string, pool: Set<string> = inYear): value is string =>
        value !== null && compareValues(against, pool).includes(value);
    // 比較の既定：比較順の一番小さい（弱い）イベント。無ければ比較順の無いイベント、前年同期
    // 作り手の既定（書式ペイン）は書式ペインの年度で、表で使う相手が表の年度に無いとき（見る人が書式ペインの年度を含まない期間を選んだ）は
    // 表の年度の候補で決め直す（書式ペインの年度で決めると、比較の列が空欄になり、上のバーの表示と食い違った）
    const defaultCompareFor = (against: string, pool: Set<string> = authorInYear) => {
        const candidates = compareValues(against, pool);
        const events = eventModel.events.filter((e) => candidates.includes(e.name));
        return (events.find((e) => e.order !== null) ?? events.at(0))?.name ?? PRIOR_YEAR;
    };
    // 表で使う既定：書式ペインの年度で決めた既定が表の年度で使えれば、それ（見る人が年度をまたいでも替わらない）。使えなければ表の年度の候補で
    // 決め直す（表の年度の候補で決めると、見る人が主を替えて年度をまたいだとき、もう一方の年度にだけあるイベントが既定になった）
    const tableDefaultFor = (against: string) => {
        const author = defaultCompareFor(against);
        return validCompare(author, against) ? author : defaultCompareFor(against, inYear);
    };
    // 比較の列：見る人が列 1〜3 ごとにシナリオと見せ方を選ぶ（表の上のバーは全期間、期間の見出しの ▾ はその期間だけ）。
    // まだ選んでいなければ既定の 1 列（比較順の一番小さいイベント）。列の並びは列 1〜3 の順
    // 比較の個々のイベントは、組織 × 月にそのイベントが無ければ、同じ系列で比較順が下のイベントへ落とす（上のイベントへは落とさない）
    const refOf = (value: string): EventRef =>
        value === PRIOR_YEAR ? { events: mainRef.events, shift: -12 } : { events: value === LATEST ? latest : fallbackOf(value, eventModel), shift: 0 };
    // 前年同期の名前は、年度の書き方と同じ {年}・{年2} に比べる相手の年度（表の年度の 1 つ前。年度をまたげば新しいほうの 1 つ前）を入れる
    const shownStart = table && table.starts.length ? maxOf(table.starts) : null;
    const priorYearWord = shownStart === null ? words.priorYear : fillYear(words.priorYear, fiscalYearNumber(shownStart - 12, calendar));
    const label = (value: string) => (value === LATEST ? words.latest : value === PRIOR_YEAR ? priorYearWord : value);
    // 選択肢の名前：ビジュアルが組むもの（最新見込み・前年同期）は、データのシナリオと見分けられるようにかっこで囲む。列の見出しは囲まない
    const choiceLabel = (value: string) => (value === LATEST || value === PRIOR_YEAR ? `（${label(value)}）` : value);
    const partnerOf = (value: string): Partner => ({ compare: value, ref: refOf(value), label: label(value) });
    const viewValues = Object.values(COMPARE_VIEWS) as string[];
    const candidates = compareValues(main);
    const chosen = viewer.compares;
    // 表に出すのは見る人の列 1〜3 のうちシナリオが今選べる列（visualState.ts の決まり）。まだ選んでいなければ既定の 1 列
    const fallback = tableDefaultFor(main);
    const viewOf = (view: string): CompareView => (viewValues.includes(view) ? (view as CompareView) : DEFAULT_COMPARE_VIEW);
    const slotsAt = (period: string | null) => {
        const { slots, own } = slotsOf(chosen, period, fallback, DEFAULT_COMPARE_VIEW);
        const shown = shownSlots(slots, candidates).map((slot) => ({ ...slot, view: viewOf(slot.view) }));
        const views = slots.map(
            (slot): SlotView => ({
                compare: slot.compare,
                view: viewOf(slot.view),
                available: slot.compare !== null && candidates.includes(slot.compare),
                label: slot.compare === null ? "" : choiceLabel(slot.compare),
            })
        );
        return { shown, views, own };
    };
    const allSlots = slotsAt(null);
    // 全期間の 1 列目の比較対象（比較の名前）
    const compare = allSlots.shown[0]?.compare ?? null;

    const format: DataDrivenFormat = {
        mainItems: mainValues.map((value) => ({ value, displayName: choiceLabel(value) })),
        main: authorMain,
        measureSettings: eventModel.measureSettings,
        rowNumbers: { targets: rowNumberTargets(built), saved: readRowNumbersSaved(dataView), scope: savedText(dataView, "numbers", "scope") ?? "" },
        years,
        fiscalYear,
        calcChoices: { ...model.calcChoices, places: withOthersPlaces(built.calcChoices.places, built, pickChoices) },
        calcSaved,
        indicatorSettings: indicatorSaved,
        scopes: { calcRows: savedText(dataView, "calcRows", "scope") ?? "", indicators: savedText(dataView, "indicators", "scope") ?? "" },
        hasOrgs: input.orgLevelNames.length > 0,
        hasPeriods: !noPeriods,
    };
    const menu: EventMenu = {
        main,
        mainBase: savedMain,
        mainItems: mainValues.map((value) => ({ value, label: choiceLabel(value) })),
        compareItems: candidates.map((value) => ({ value, label: choiceLabel(value) })),
        compares: { all: allSlots.views, fallback, view: DEFAULT_COMPARE_VIEW },
    };
    if ((selectedStart === undefined && !noPeriods) || table === null) {
        return { ...empty([]), warnings, format, menu, landing: [], indicatorSubtotals, ...(subtotalsOff.length > 0 ? { indicatorSubtotalsOff: subtotalsOff } : {}) };
    }

    const periodColumns = table.columns;

    // 期間ごとの比較の列：見る人が「この期間だけ」の列を持っていればそれ、無ければ全期間と同じ。列 1〜3 の順
    const partners = new Map(candidates.map((value): [string, Partner] => [value, partnerOf(value)]));
    const periodSlots = new Map(periodColumns.map((period) => [period.key, slotsAt(periodNameOf(period))]));
    const periodSpecs = new Map(
        periodColumns.map((period): [string, CompareColumnSpec[]] => [
            period.key,
            periodSlots.get(period.key)!.shown.map((slot) => ({ compare: slot.compare, partner: partners.get(slot.compare)!, view: slot.view, slot: slot.index })),
        ])
    );
    const specsAt = (key: string) => periodSpecs.get(key) ?? [];
    // どこかの期間で使う比較対象（組織のブロックの名乗りを調べる）
    const usedCompares = candidates.filter((value) => Array.from(periodSpecs.values()).some((specs) => specs.some((spec) => spec.compare === value)));
    const compareLabel = compare === null ? "" : label(compare);
    const swap = settings.comparison.diffSwap.value;
    const valueFirst = settings.comparison.valueFirst.value;
    const toneMode = dropdownValue(settings.comparison.toneMode, TONE_MODES.both);
    const barColumns = dropdownValue(settings.comparison.barColumns, BAR_COLUMNS.none);
    /** データ バーを表示しうるセル（表をすべて組んでから、まとめて長さを決める） */
    const barSources: Array<BarSource & { cell: Cell }> = [];
    const subtotalsBelow = dropdownValue(settings.rows.accountTotal, "bottom") !== "top";

    // 表示単位：金額の行の、年度の通期の値（主と比較）の最大で、表全体で 1 つに決める。
    // 列ごとに単位が動くと横に比べられない。出す列の出し入れで単位が変わらないよう、出している列には寄らない
    // 見る人が科目を選んでも単位が変わらないよう、組み直す前の行で決める
    const valueRows = built.display.filter((d) => !["heading", "blank"].includes(d.def.type));
    // 選べる比較対象を全部含める（見る人が比較の列を出し入れしても単位が変わらない）
    const unitRefs = [mainRef, ...candidates.map(refOf)];
    // 行別の数値書式（書式ペインの枠）。対象は段か行で、表全体 → 段 → 上の行から自分の行の順に重ねる（rowNumbers.ts）
    const rowNumberSaved = readRowNumbersSaved(dataView);
    const overrides = rowNumberOverrides(
        rowNumberSaved,
        rowNumberTargets(built).map((t) => t.value),
        (message) => warnings.push(message)
    );
    // 組み直す前の行（単位を決める。見る人がその他・うちにして表から消えた科目も入れる。入れないと、科目を選ぶだけで表全体の単位が
    // 変わった）と、組み直したあとの行（見る人がまとめた「その他」・小計のうち）の両方で
    const rowOverride = overrides.size > 0 ? new Map([...resolveRowNumbers(built, overrides), ...resolveRowNumbers(model, overrides)]) : new Map<string, RowNumberOverride>();
    /** 行の書式の上書き（#,0h など）。読めなければ知らせて金額のまま */
    const formatCache = new Map<string, RowFormat | null>();
    const ownFormatOf = (code: string): RowFormat | null => {
        const text = rowOverride.get(code)?.format?.trim();
        if (!text) return null;
        // 計算行・指標の行は「金額」と書けば金額（表示単位で割る）。科目の木の行の書式は、字の無い形も数（割らない）
        const own = ((def) => def !== undefined && ownRow(def))(model.rows.get(code) ?? built.rows.get(code));
        const cacheKey = `${own ? "own" : "tree"}\u0000${text}`;
        if (!formatCache.has(cacheKey)) {
            if (own && (text === "金額" || text === "値")) formatCache.set(cacheKey, AMOUNT_FORMAT);
            else {
                const parsed = parseRowFormat(text);
                if (!parsed.ok) warnings.push(`「数値」カードの設定の書式「${text}」が読めない。その行の書式のまま出した`);
                formatCache.set(cacheKey, parsed.ok ? (parsed.format.kind === "amount" ? { ...parsed.format, kind: "number" } : parsed.format) : null);
            }
        }
        return formatCache.get(cacheKey) ?? null;
    };
    // 率のメジャー（利益率など、% の書式）を指標として表に出すと、四半期・通期などの値は月の値の合計か期末の月の値になり、
    // 期間の率にならない（ビジュアルには月の値しか届かず、期間で計算し直せない）。月より長い列があるときだけ知らせる。
    // 行の書式は「数値」カードでその行に決めた書式、無ければ古い「指標」カードの書式（2.1.7.15 から書式は「数値」カードで決める）
    if (periodColumns.some((period) => period.months.length > 1)) {
        const rates = indicatorSaved.filter(
            (s, i) =>
                s.placement !== INDICATOR_MODES.hidden &&
                (isPercentFormat(input.indicators[i]?.formatString) || (ownFormatOf(s.code) ?? indicatorFormat(s.format, s.name, () => {}, s.measureFormat)).kind === "percent")
        );
        if (rates.length > 0) {
            warnings.push(
                `指標「${rates.map((s) => s.name).join("」「")}」は率のメジャー（% の書式）なので、四半期・通期などの列は月の値の合計か期末の月の値になり、期間の率にならない。` +
                    "分子と分母のメジャーを指標に入れて配置を「表に出さない（計算行で使う）」にし、計算行の「割り算」で作ると、どの期間も分子の合計 ÷ 分母の合計になる"
            );
        }
    }

    // 表の単位は、固定の単位か書式で上書きした行を除いて決める（除かないと、千円で見せる区分の大きさで表全体の単位が決まる）。
    // 上書きごとの最大は、単位だけ変えて桁を表全体（自動）に合わせるときの桁に使う
    const overrideMax = new Map<string, number>();
    let maxAbs = 0;
    for (const { def } of valueRows) {
        if (def.format.kind !== "amount" || ownFormatOf(def.code)) continue;
        const override = rowOverride.get(def.code);
        const ownUnit = override?.unitType !== undefined ? overrideKey(override) : null;
        for (const ref of unitRefs) {
            for (const months of [...table.starts.map((start) => Array.from({ length: 12 }, (_, i) => start + i)), ...yearMonths.map((m) => [m])]) {
                const v = calc.aggregate(def.code, ref, months);
                if (v === null) continue;
                if (ownUnit !== null) overrideMax.set(ownUnit, Math.max(overrideMax.get(ownUnit) ?? 0, Math.abs(v)));
                else maxAbs = Math.max(maxAbs, Math.abs(v));
            }
        }
    }
    const unitType = dropdownValue(settings.numbers.unitType, "auto");
    const notation = dropdownValue(settings.numbers.unitNotation, "japanese");
    const precision = dropdownValue(settings.numbers.precision, "auto");
    const unitDef = resolveUnit(unitType === "auto" ? tableAutoUnitKey(maxAbs, notation) : unitType, maxAbs, notation, precision);
    const unit: AmountUnit = {
        divisor: unitDef.divisor,
        decimals: precision === "auto" ? (maxAbs / unitDef.divisor < 100 && unitDef.divisor > 1 ? 1 : 0) : Math.max(0, parseInt(precision, 10) || 0),
    };
    // 単位文字は書式ペインの字のまま。空にすれば付けない（値の欄は金額とは限らない。以前は空でも「円」に戻していた）。保存が無ければ既定の「円」
    const currency = (settings.numbers.currency.value ?? DEFAULT_CURRENCY).trim();
    // 表の上の単位は、表全体の単位で出す金額の行があるときだけ（どの行も単位か書式を上書きし、計算行も無ければ出さない）
    const hasAmountRows = valueRows.some(
        (d) => d.def.format.kind === "amount" && !ownFormatOf(d.def.code) && rowOverride.get(d.def.code)?.unitType === undefined && rowOverride.get(d.def.code)?.currency === undefined
    );

    const sign: SignOptions = {
        negative: dropdownValue(settings.numbers.negativeStyle, NEGATIVE_STYLES.triangle),
        zero: dropdownValue(settings.numbers.zeroStyle, ZERO_STYLES.zero),
        diffZero: dropdownValue(settings.numbers.diffZeroStyle, ZERO_STYLES.plusMinus),
        negativeZero: settings.numbers.negativeZero.value,
        negativeValue: dropdownValue(settings.numbers.negativeValue, "show"),
        positiveValue: dropdownValue(settings.numbers.positiveValue, "show"),
    };
    interface RowNumbers {
        unit: AmountUnit;
        sign: SignOptions;
        /** 表全体と違う単位の行の名前に添える（（千円））。添えるのは、親と単位の違う行だけ（rowSuffix） */
        suffix: string;
        word: string;
        currency: string;
        format: RowFormat | null;
    }
    /** 行の数値の設定：上書きしていればその設定、ほかは表全体 */
    const numbersByKey = new Map<string, RowNumbers>();
    const tableNumbers: RowNumbers = { unit, sign, suffix: "", word: unitDef.unitWord, currency, format: null };
    const numbersOf = (code: string): RowNumbers => {
        const override = rowOverride.get(code);
        if (!override) return tableNumbers;
        const key = overrideKey(override);
        const known = numbersByKey.get(key);
        if (known) return known;
        const own = override.unitType !== undefined;
        const ownMax = overrideMax.get(key) ?? 0;
        const def = own ? resolveUnit(override.unitType!, ownMax, notation, precision) : unitDef;
        const decimals =
            override.precision !== undefined
                ? Math.max(0, parseInt(override.precision, 10) || 0)
                : own && precision === "auto"
                  ? ownMax / def.divisor < 100 && def.divisor > 1
                      ? 1
                      : 0
                  : unit.decimals;
        const rowCurrency = override.currency?.trim() || currency;
        const value: RowNumbers = {
            unit: { divisor: def.divisor, decimals },
            sign: {
                negative: override.negativeStyle ?? sign.negative,
                zero: override.zeroStyle ?? sign.zero,
                diffZero: override.diffZeroStyle ?? sign.diffZero,
                negativeZero: override.negativeZero !== undefined ? override.negativeZero === "on" : sign.negativeZero,
                negativeValue: override.negativeValue ?? sign.negativeValue,
                positiveValue: override.positiveValue ?? sign.positiveValue,
            } as SignOptions,
            // 表全体と違う単位・通貨の行に添える。表の上の単位を出していない（どの金額の行も単位を上書きした）なら、同じ単位の行にも添える
            // （添えないと、単位がどこにも出ない表になった）
            // 書式で字を付けた行（#,0台）は金額でないので添えない（表示単位を変えると「台数（円）」になっていた）
            suffix:
                (own || rowCurrency !== currency) && (def.divisor !== unitDef.divisor || rowCurrency !== currency || !hasAmountRows) && (ownFormatOf(code)?.kind ?? "amount") === "amount"
                    ? `（${def.unitWord}${rowCurrency}）`
                    : "",
            word: def.unitWord,
            currency: rowCurrency,
            format: ownFormatOf(code),
        };
        numbersByKey.set(key, value);
        return value;
    };
    /** 単位を名前に添える行：親と単位・通貨の違う行（親の行の名前に添えてあれば、子には添えない） */
    const parentOfRow = parentsOf(model);
    const rowSuffix = (code: string): string => {
        const own = numbersOf(code);
        if (!own.suffix) return "";
        const parent = parentOfRow.get(code);
        const above = parent !== undefined ? numbersOf(parent) : null;
        return above && above.suffix === own.suffix ? "" : own.suffix;
    };

    // 見出しは 2 行。2 段の列はセルの上下と同じ順に「修正予算差」「修正予算比」
    const columns: ValueColumn[] = [];
    const periods: PeriodHeader[] = [];
    const titled = (items: TooltipItem[] | undefined) => {
        const title = items?.map((item) => `${item.displayName}=${item.value}`).join(" / ");
        return title && items ? { title, tooltip: items } : {};
    };
    for (const period of periodColumns) {
        const specs = specsAt(period.key);
        const here = periodSlots.get(period.key)!;
        periods.push({ key: period.key, label: period.label, kind: period.kind, span: 1 + specs.length, months: period.months, slots: here.views, own: here.own });
        // 最新値の主は、期間に使ったイベントが 1 つならその名前、混ざれば一番弱い名前（書き換えれば、その見出し）
        const isMonth = period.kind === "month";
        const mainUsed = main === LATEST ? calc.eventsByMonth(mainRef, period.months) : null;
        // データの無い期間は「―」（空の見出しだと、列がずれたように見える）
        const mainHeader = mainUsed ? latestName(mainUsed, latestRule, isMonth) || "―" : main;
        const mainItems = main === LATEST ? byOrgItems(breakdownItems(mainUsed), calc.eventsByOrgMonth(mainRef, period.months)) : undefined;
        const inPeriod: ValueColumn[] = [{ periodKey: period.key, periodKind: period.kind, kind: "main", header: mainHeader, sub: "", ...titled(mainItems) }];
        for (const spec of specs) {
            const at = spec.partner;
            // 比較の月ごとの内訳：下のイベントへ落とした月があるとき（期間を通して落としたときも）と、最新見込み・前年同期でイベントが混ざるとき。
            // 差の列も比較の名前を名乗るので、比較の値の列を出していなくても内訳が分かるよう、同じツールチップを付ける
            const used = at.ref.events.length > 1 ? calc.compareEventsByMonth(mainRef, at.ref, period.months) : null;
            const merged = at.compare === PRIOR_YEAR || at.compare === LATEST ? breakdownItems(used) : breakdownItems(used, at.compare);
            const items = used ? byOrgItems(merged, calc.compareEventsByOrgMonth(mainRef, at.ref, period.months)) : merged;
            // 比較の最新値も、主と同じ決まりで名乗る（使ったうち一番弱い名前か、書き換えた見出し）。同じ期間のほかの比較の列と
            // 同じ名前になるなら「最新値」（修正予算の列と並んで「修正予算差」が 2 本になるのを避ける）
            const ownLatest = at.compare === LATEST && used ? latestName(used, latestRule, isMonth) : "";
            const compareName = ownLatest && !specs.some((other) => other.partner.compare !== LATEST && other.partner.label === ownLatest) ? ownLatest : at.label;
            const [header, sub] = compareHeaderLines(compareName, spec.view, swap, words);
            inPeriod.push({
                periodKey: period.key,
                periodKind: period.kind,
                kind: spec.view === COMPARE_VIEWS.value ? "compare" : "diff",
                compare: spec.compare,
                view: spec.view,
                slot: spec.slot,
                periodName: periodNameOf(period),
                header,
                sub,
                ...titled(items),
            });
        }
        columns.push(...arrangePeriod(inPeriod, specs, valueFirst));
    }

    // 組織のブロックの木。組織の欄が無ければ null（表は 1 つ）
    const tree = buildOrgTree(input.orgs, input.orgLevelNames.length, settings.segments.rootName.value.trim() || DEFAULT_ROOT_NAME, settings.segments.subtotalName.value.trim());
    format.hasRoot = tree?.root.path === null;
    const hasSubtotal = (node: OrgNode): boolean => node.children.some((child) => child.children.length > 0 || hasSubtotal(child));
    format.hasSubtotals = tree !== null && ((tree.root.path !== null && tree.root.children.length > 1) || hasSubtotal(tree.root));
    const hierarchy = accountTree(model, settings.rows.stepParents.value);
    const hierarchySaved = readHierarchyOverrides(dataView.metadata.objects);
    const hierarchyTargets: powerbi.IEnumMember[] = [];
    const hierarchyLevels = { account: new Set<number>(), org: new Set<number>() };
    const accountTargets = (nodes: AccountNode[], path: string[]) => nodes.forEach(n => {
        const names = [...path, n.row.def.name];
        // 合計行は、うちだけ（見る人が区分をうちにした）でも対象にする。指標の行の下の「行」の階層の行は、段だけ対象にする（行ごとに並べると多い）
        if ((n.children.length || (n.row.def.code === TOTAL_KEY && n.following.length)) && !isIndicatorLevel(n.row.def.code)) {
            hierarchyLevels.account.add(path.length);
            hierarchyTargets.push({ value: `account:node:${n.row.def.code}`, displayName: `行：${names.join(" / ")}` });
        }
        accountTargets(n.children, names);
    });
    if (hierarchy) {
        accountTargets(hierarchy.roots, []);
        warnings.push(...hierarchy.warnings);
    }
    // セグメントの段の名前は、一番上の欄（事業部）をレベル 1 にする。一番上の段が 2 つ以上のときに足す合計の段は「合計」と呼び、番号を付けない
    // （以前は合計をレベル 1 と数え、事業部を横積みにしたつもりで合計を選んでいた。2026-10-21 ユーザー）。保存する値（org:level:N）は変えない
    const rootLevel = tree !== null && tree.root.column < 0;
    const levelName = (kind: "account" | "org", level: number) => kind === "org" && rootLevel
        ? (level === 0 ? `${tree!.root.label}（すべてのセグメントの合計）` : `レベル ${level} のセグメントすべて`)
        : `レベル ${level + 1} の${kind === "account" ? "行" : "セグメント"}すべて`;
    if (tree) for (const node of allNodes(tree.root)) {
        hierarchyLevels.org.add(node.column + (tree.root.column < 0 ? 1 : 0));
        hierarchyTargets.push({ value: `org:node:${node.path ?? ROOT_FOLD}`, displayName: `セグメント：${node.path?.split(ORG_SEPARATOR).join(" / ") ?? node.label}` });
    }
    hierarchyTargets.unshift(...(["account", "org"] as const).flatMap(kind => Array.from(hierarchyLevels[kind]).sort((a, b) => a - b)
        .map(level => ({ value: `${kind}:level:${level}`, displayName: levelName(kind, level) }))));
    format.hierarchy = { targets: hierarchyTargets, saved: hierarchySaved, scopes: { account: savedText(dataView, "rows", "scope") ?? "", org: savedText(dataView, "segments", "scope") ?? "" } };
    // セグメントごとに隠す行（書式ペイン）。選択肢はセグメント（全社を含む）と、表の行（科目・指標・計算行。名前は上の行からの道筋）
    const segmentRowsSaved = readSegmentRows(dataView.metadata.objects);
    const rowChildren = new Map<string, string[]>();
    for (const [kid, parent] of parentOfRow) rowChildren.set(parent, [...(rowChildren.get(parent) ?? []), kid]);
    if (tree) {
        const rowPath = (code: string): string[] => {
            const parent = parentOfRow.get(code);
            return [...(parent !== undefined ? rowPath(parent) : []), model.rows.get(code)?.name ?? code];
        };
        format.segmentRows = {
            orgs: allNodes(tree.root).map((node) => ({ value: node.path ?? ROOT_FOLD, displayName: node.path?.split(ORG_SEPARATOR).join(" / ") ?? node.label })),
            // 指標の行の下の「行」の階層の行は入れない（指標の行を隠せば一緒に隠れる）
            rows: model.display
                .filter((d) => d.def.type !== "heading" && d.def.type !== "blank" && !isIndicatorLevel(d.def.code))
                .map((d) => ({ value: d.def.code, displayName: rowPath(d.def.code).join(" / ") })),
            saved: segmentRowsSaved,
            parents: Array.from(rowChildren.keys()),
        };
    }
    // 折りたたみ：閉じた行の下の行を隠す（どの組織のブロックでも同じ）。囲みの帯は見えている行で引き直す。
    // 組織のブロックがあれば、行は既定で閉じる。組織の欄が無ければ既定で開く。見る人の保存は既定から切り替えた行
    // セグメントのブロックがあれば、行の開き閉じはブロックごとに覚える（保存はブロックの道筋とコードの組 = 行のキー）。1 つのブロックで科目を
    // 開いても、ほかのブロックは開かない
    const foldableCodes = hierarchy?.parents ?? model.display.filter(foldable).map((d) => d.def.code);
    const rowsClosedByDefault = tree !== null;
    const openRows = new Set(viewer.openRows);
    const foldKey = (prefix: string, code: string) => (tree ? `${prefix}\u0001${code}` : code);
    // その他・小計をうちにした行と、指標の行の下の「行」の階層（指標の行と、その中の区分・中分類）は、既定で閉じる。行を既定で開く表（セグメントなし）では、
    // 見る人の「閉じた行」の記録を反転して読む（押すと開く）
    const closedByDefault = new Set(
        foldableCodes.filter((code) => code.startsWith(OTHERS_KEY) || code.startsWith(UNDER_KEY) || (code.startsWith(INDICATOR_KEY) && (model.rows.get(code)?.children ?? []).some(isIndicatorLevel)))
    );
    const closedRowsSet = new Set(viewer.closedRows);
    const closedIn = (prefix: string) =>
        new Set(rowsClosedByDefault
            ? foldableCodes.filter((code) => !openRows.has(foldKey(prefix, code)))
            : foldableCodes.filter((code) => closedRowsSet.has(code) !== closedByDefault.has(code)).concat(viewer.closedRows.filter((code) => !foldableCodes.includes(code))));
    const shownIn = (closedSet: Set<string>) => {
        const hiddenSet = hiddenRows(model.display, model.attached, closedSet, model.following);
        return model.display.filter((d) => !hiddenSet.has(d.def.code));
    };
    const closed = closedIn("");
    const shown = shownIn(closed);
    const bands = shown.map((): Band[] => []);
    /**
     * 表の行（1 つの組織のブロック、組織の欄が無ければ表全体）。org はツールチップに出す組織の名前。
     * 組織のブロックの最新見込みは、その組織で使ったイベントを名乗る（列の見出しは全社で使ったイベント。事業B に見通しが無い月は実績）。
     * 比較も、下のイベントへ落としたり最新見込みで混ざったりしたら、その組織で使ったイベントを名乗る（事業B の 4 月の修正予算は期初予算。
     * ）。期間の中で混ざれば、比較の最新見込みは「最新見込み」、個々のイベントは使ったイベントを比較順の候補の並びで
     * 並べる（修正予算・期初予算）
     */
    /**
     * 行を押したときに絞る科目：科目の行はその科目、区分・中分類の小計・見出しはその下の科目すべて、段階の行（営業利益・合計行など）は足す区分の科目、
     * 計算行は式が引く行の科目。科目の無い行（指標・指標だけを引く計算行）は科目では絞らず、組織のブロックの組織（セルはその月も）で絞る
     * （codes が空。指標の値は科目に依らないので。2026-10-20 ユーザー「指標行を押してもフィルタされない」）。
     * 段階の行・計算行も選べないと、押すと空いた所を押したことになって選択が解け、ほかの組織のブロックまで明るくなった（2026-10-08 ユーザー）
     */
    const selectCodes = new Map<string, string[] | null>();
    const codesOf = (code: string): string[] | null => {
        const known = selectCodes.get(code);
        if (known !== undefined) return known;
        const def = model.rows.get(code);
        let result: string[] | null = null;
        if (isAccountRow(def)) result = [code];
        // その他はまとめた科目
        // その他はまとめた科目。小計をうちにした行は、その小計の科目すべて
        else if (def?.type === "others") result = def.summands.flatMap((s) => codesOf(s.code) ?? [s.code]);
        else if (def?.type === "breakdown" && def.summands.length > 0) result = def.summands.flatMap((s) => codesOf(s.code) ?? []);
        else if (def && (def.type === "subtotal" || def.type === "heading")) {
            // 子と足す行（見る人がその他・うちにして子から外した科目も、親の合計には入っている）
            const codes = Array.from(new Set([...def.children, ...def.summands.map((s) => s.code)].flatMap((child) => codesOf(child) ?? [])));
            result = codes.length > 0 ? codes : null;
        } else if (def && (def.type === "step" || def.type === "calc")) {
            selectCodes.set(code, null);
            const codes = Array.from(new Set([...def.summands.map((s) => s.code), ...def.refs].flatMap((ref) => codesOf(ref) ?? [])));
            result = codes.length > 0 ? codes : null;
        }
        selectCodes.set(code, result);
        return result;
    };
    // ツールヒントの名前は見出しと同じ（見出しを「事業」「科目」にしたらツールヒントも）
    const tooltipNames = headerNames(settings);
    const tableRows = (
        calc: Calculator,
        prefix: string,
        org: string | null,
        whole: boolean,
        rowsIn: DisplayRow[] = shown,
        bandsIn: Band[][] = bands,
        orgPath: string | null = null,
        has: (code: string) => boolean = () => true,
        closedSet: Set<string> = closed
    ): TableRow[] => {
        // 「その他」にまとめた行が小計（中分類）なら、その下の行にデータがあるか（小計そのものはファクトを持たない）
        const hasRow = (code: string): boolean => has(code) || (model.rows.get(code)?.summands ?? []).some((s) => s.code !== code && hasRow(s.code));
        const ownHeaders = new Map(
            periodColumns.map((period): [string, string | null] => [period.key, !whole && main === LATEST ? latestName(calc.eventsByMonth(mainRef, period.months), latestRule, period.kind === "month") || null : null])
        );
        const ownCompares = new Map(
            usedCompares.map((value): [string, Map<string, string | null>] => [
                value,
                new Map(
                    periodColumns.map((period): [string, string | null] => {
                        const at = partners.get(value)!;
                        if (whole || at.compare === PRIOR_YEAR || at.ref.events.length <= 1) return [period.key, null];
                        const used = new Set(Array.from(calc.compareEventsByMonth(mainRef, at.ref, period.months).values()).flat());
                        if (used.size <= 1) return [period.key, used.size === 1 ? Array.from(used)[0] : null];
                        return [period.key, at.compare === LATEST ? latestName(used, latestRule, period.kind === "month") : at.ref.events.filter((e) => used.has(e)).join("・")];
                    })
                ),
            ])
        );
        return rowsIn.map((row, index) => {
            const { depth } = row;
            const { unit: rowUnit, sign: rowSign, word, currency: rowCurrency, format: ownFormat } = numbersOf(row.def.code);
            const suffix = rowSuffix(row.def.code);
            const plain = othersNamed(row.def, hasRow, settings.rows.othersCount.value);
            // 行別の書式で書式を上書きした行（#,0h）は、その書式で出す（科目の木は金額の行だけ。計算行・指標の行は比率の行も）
            const reformatted = ownFormat && (plain.format.kind === "amount" || ownRow(plain)) ? { ...plain, format: ownFormat } : plain;
            // 行別の数値書式で良し悪し（差の色の向き）を上書きした行
            const ownGood = goodOfSaved(rowOverride.get(row.def.code)?.good);
            const formatted = ownGood !== null ? { ...reformatted, good: ownGood } : reformatted;
            // 単位を数字のあとに置くとき、金額の行は数字に単位の字を付ける（ツールチップは円まで出すので付けない）
            const named = unitInCell && formatted.format.kind === "amount" ? { ...formatted, format: { ...formatted.format, suffix: `${word}${rowCurrency}` } } : formatted;
            const blankRow = named.type === "heading" || named.type === "blank";
            // 単位を行の名前の横に置くとき：値の行は（百万円）、単位の字のある指標は数字から字を外して（台）。比率の % は数字に残す
            const nameUnit = !unitByName || blankRow ? "" : named.format.kind === "amount" ? `（${word}${rowCurrency}）` : named.format.kind === "number" && named.format.suffix.trim() ? `（${named.format.suffix.trim()}）` : "";
            // ツールチップの正確な値は単位の字を付けたまま（def.format）。表のセルだけ外す
            const def = nameUnit && named.format.kind === "number" ? { ...named, format: { ...named.format, suffix: "" } } : named;
            const exact = formatted.format;
            // 表全体と違う単位の区分は、区分の行（一番上の段）の名前に単位を添える
            // ツールチップは名前だけ（値は円まで出すので、単位の添えは付けない）
            const shownName = unitByName || unitInCell ? named.name : suffix ? named.name + suffix : named.name;
            const cells: Cell[] = [];
            const rowBar = rowOverride.get(row.def.code)?.bar;
            const barUnit = unitOf(def.format, rowCurrency);
            /** セルのバーのもと。値が無い・数字を出さないセルには付けない */
            const withBar = (cell: Cell, kind: BarKind, value: number | null, period: PeriodKind, column: BarKind = kind): Cell => {
                if (value === null || rowBar === BAR_ROWS.off || cell.text === "" || cell.text === NOT_AVAILABLE || cell.text === nonPositiveText) return cell;
                bars.set(cell, { kind, column, value, period, unit: barUnit, segment: prefix, row: def.code, forced: rowBar === BAR_ROWS.on });
                return cell;
            };
            const bars = new Map<Cell, Omit<BarSource, "apply">>();
            const mainBar = barColumns === BAR_COLUMNS.main || barColumns === BAR_COLUMNS.value || barColumns === BAR_COLUMNS.all;
            const compareBar = barColumns === BAR_COLUMNS.value || barColumns === BAR_COLUMNS.all;
            const diffBar = barColumns === BAR_COLUMNS.diff || barColumns === BAR_COLUMNS.all;
            for (const period of periodColumns) {
                if (blankRow) {
                    columns.filter((c) => c.periodKey === period.key).forEach(() => cells.push({ text: "", tone: null }));
                    continue;
                }
                const mainValue = calc.aggregate(def.code, mainRef, period.months);
                const specs = specsAt(period.key);
                const results = specs.map((spec) => calc.compare(def.code, mainRef, spec.partner.ref, period.months));
                // ツールチップ：表は単位で丸めるので、その期間の主・比較・差・比の正確な値をまとめて出す（どのセルでも同じ）。
                // 指標の行はメジャー 1 本ずつのまとまりでイベントを採るので、列の見出しと違うイベントの値のことがある。そのイベントを名乗る
                // （見通しに人数が無い月の人数は修正予算）
                const columnMain = ownHeaders.get(period.key) ?? columns.find((c) => c.periodKey === period.key && c.kind === "main")?.header ?? "";
                // 混ざったときの名乗りは列の見出しと同じ：主と最新見込みの相手は「最新見込み」、個々のイベントの相手は使ったイベントを候補の並びで
                // （見通し・修正予算。どちらも「最新見込み」を名乗ると、比較の列が複数のときツールチップで見分けられない）
                const ownName = (ref: EventRef, fallback: string, latestLike = true) => {
                    if (!def.code.startsWith(INDICATOR_KEY) || ref.events.length <= 1) return fallback;
                    const used = calc.rowEventsByMonth(def.code, ref, period.months);
                    if (latestLike) return latestName(used, latestRule, period.kind === "month") || fallback;
                    const all = new Set(Array.from(used.values()).flat());
                    return all.size === 0 ? fallback : ref.events.filter((e) => all.has(e)).join("・");
                };
                const mainName = ownName(mainRef, columnMain);
                // 比較の相手ごとに、比較の値・差と、比か率（その相手の列が率を出していれば率、比を出していれば比、どちらも無ければ比）。
                // 同じ名前で同じ値の相手（同じシナリオを 2 つの列に選んだとき、組織のブロックで落とした先が同じになった相手）は 1 度だけ。
                // 名前だけでまとめない：別々の相手が期間の中でイベントが混ざって同じ名前を名乗っても、値が違えば両方出す
                const partners: TooltipItem[] = [];
                const named = specs.map((spec) => {
                    const at = spec.partner;
                    return at.compare === PRIOR_YEAR ? at.label : ownName(at.ref, ownCompares.get(spec.compare)?.get(period.key) ?? at.label, at.compare === LATEST);
                });
                // 最新値の相手が、ほかの相手と同じ名前（一番弱いシナリオの名前）になるなら「最新値」を名乗る（見分けられるように）
                const keys = specs.map((spec, i) => {
                    const clash = spec.partner.compare === LATEST && named.some((other, j) => j !== i && specs[j].partner.compare !== LATEST && other === named[i]);
                    const name = clash ? spec.partner.label : named[i];
                    return { name, key: `${name}\u0001${results[i].compare}` };
                });
                specs.forEach((_, i) => {
                    const { name, key } = keys[i];
                    if (keys.findIndex((k) => k.key === key) !== i) return;
                    const result = results[i];
                    const views = specs.filter((_, j) => keys[j].key === key).map((o) => o.view);
                    const rate = views.some((v) => v === COMPARE_VIEWS.rate || v === COMPARE_VIEWS.diffRate);
                    const ratio = views.some((v) => v === COMPARE_VIEWS.ratio || v === COMPARE_VIEWS.diffRatio) || !rate;
                    partners.push(
                        { displayName: name, value: formatExact(result.compare, exact, rowCurrency, rowSign) },
                        { displayName: `${name}${words.diff}`, value: formatExact(result.diff, exact, rowCurrency, rowSign, true) }
                    );
                    // 比率の行の比・率は意味が無い（差のポイントだけ）
                    if (def.format.kind === "percent") return;
                    if (ratio) partners.push({ displayName: `${name}${words.ratio}`, value: formatRatio(result.main, result.compare, 1 + EXACT_EXTRA_DECIMALS, ratioCap, ratioPositive) });
                    if (rate) partners.push({ displayName: `${name}${words.rate}`, value: formatRate(result.main, result.compare, rowSign, 1 + EXACT_EXTRA_DECIMALS, ratioCap) });
                });
                const values: TooltipItem[] = [{ displayName: mainName, value: formatExact(mainValue, exact, rowCurrency, rowSign) }, ...partners].filter(
                    (item) => item.value !== ""
                );
                const tooltip: TooltipItem[] | undefined =
                    mainValue === null && results.every((result) => result.compare === null)
                        ? undefined
                        : [
                              ...(org !== null ? [{ displayName: tooltipNames.segment, value: org }] : []),
                              { displayName: tooltipNames.row, value: def.name },
                              ...(def.type === "others" ? [{ displayName: "まとめた行", value: othersList(def, hasRow, (code) => model.rows.get(code)?.name ?? code) }] : []),
                              { displayName: "期間", value: period.label },
                              ...values,
                          ];
                const withTooltip = (cell: Cell): Cell => (tooltip ? { ...cell, tooltip } : cell);
                // 割り算の「0 以下なら空」で出さなかったセルには、決めた字を出す（空欄だと値が無いのか出さないのか読めない）
                const mainText = mainValue === null && nonPositiveText && calc.suppressed(def.code, mainRef, period.months) ? nonPositiveText : formatRowValue(mainValue, def.format, rowUnit, rowSign, ratioCap);
                const mainCell = withTooltip({ text: mainText, tone: null });
                const inPeriod: Cell[] = [mainBar ? withBar(mainCell, "value", mainValue, period.kind) : mainCell];
                specs.forEach((spec, i) => {
                    const result = results[i];
                    const hidden = nonPositiveText ? calc.suppressedCompare(def.code, mainRef, spec.partner.ref, period.months, result) : { main: false, compare: false };
                    if (spec.view === COMPARE_VIEWS.value) {
                        const cell = withTooltip({ text: hidden.compare ? nonPositiveText : formatRowValue(result.compare, def.format, rowUnit, rowSign, ratioCap), tone: null });
                        inPeriod.push(compareBar ? withBar(cell, "value", result.compare, period.kind) : cell);
                        return;
                    }
                    if (hidden.main || hidden.compare) {
                        inPeriod.push(withTooltip({ text: nonPositiveText, tone: null }));
                        return;
                    }
                    // 色は表に出る差の符号で決める（ちょうど 0 は塗らない、丸めた ▲0・+0 は向きで塗る）。比・率だけの列も差の向きで塗る
                    const tone = toneOf(diffSign(result.diff, def.format, rowUnit, rowSign), def.good, toneMode);
                    const cell = withTooltip(
                        diffCell(result.main, result.compare, tone, def.format.kind === "percent", spec.view, swap, rowSign, ratioCap, ratioPositive, () =>
                            formatDiff(result.diff, def.format, rowUnit, rowSign, ratioCap)
                        )
                    );
                    // 比・率だけの列は 100% からの増減、ほかは差（比率の行はどの見せ方でも差のポイント。diffCell と同じ）
                    const ratioColumn = spec.view === COMPARE_VIEWS.ratio || spec.view === COMPARE_VIEWS.rate;
                    const ratioOnly = def.format.kind !== "percent" && ratioColumn;
                    const change = !ratioOnly ? result.diff : result.diff === null || !result.compare ? null : result.diff / Math.abs(result.compare);
                    inPeriod.push(diffBar ? withBar(cell, ratioOnly ? "ratio" : "diff", change, period.kind, ratioColumn ? "ratio" : "diff") : cell);
                });
                cells.push(...arrangePeriod(inPeriod, specs, valueFirst));
            }
            return {
                key: `${prefix}\u0001${def.code}`,
                code: def.code,
                name: shownName,
                ...(nameUnit ? { unit: nameUnit } : {}),
                ...(blankRow ? {} : { measure: measureOf(formatted.format) }),
                ...(rowOverride.get(def.code)?.caption?.trim() ? { unitCaption: rowOverride.get(def.code)!.caption!.trim() } : {}),
                type: def.type,
                ...(def.continued ? { continued: true } : {}),
                depth,
                bands: bandsIn[index],
                cells: cells.map(cell => withSource(bars.get(cell), { ...cell, parts: valueParts(cell.text, [def.format.suffix, `%${def.format.suffix}`, `pt${def.format.suffix}`, "%", "pt"]),
                    ...(cell.sub !== undefined ? { subParts: valueParts(cell.sub, ["%", "pt"]) } : {}) })),
                ...(foldable(row) ? { open: !closedSet.has(def.code), fold: foldKey(prefix, def.code), ...(subtotalsBelow ? { toggleAbove: true } : {}) } : {}),
                ...(codesOf(def.code)
                    ? { select: { codes: codesOf(def.code)!, org: orgPath, ...(def.type === "breakdown" && def.code.startsWith(UNDER_KEY) ? { covers: true } : {}) } }
                    : blankRow ? {} : { select: { codes: [], org: orgPath } }),
                orgPath,
                // 太字：行別の書式で選んでいればそれ、無ければ指標カードの古い設定（2.1.7.14 まで）
                ...((bold) => (bold === "on" ? { bold: true } : bold === "off" ? { bold: false } : boldRows.has(def.code) ? { bold: true } : {}))(ownRow(def) ? rowOverride.get(def.code)?.bold : undefined),
            };
        });
    };

    /** 出来上がったセルに、バーのもとをつなぐ（長さは表をすべて組んでから決めて、このセルに書く） */
    const withSource = (source: Omit<BarSource, "apply"> | undefined, cell: Cell): Cell => {
        if (source) barSources.push({ ...source, cell, apply: (bar) => (cell.bar = bar) });
        return cell;
    };

    // 組織のブロック：開いた組織は子のブロックと計のブロック、閉じた組織は計の表（子を隠す）。ブロックの値はその組織より下のファクトで
    const rows: TableRow[] = [];
    let layout: LayoutPlan | undefined;
    {
        const options = (kind: "account" | "org", id: string, level: number) => hierarchyOptions({ ...settings.rows, ...settings.segments } as unknown as HierarchyDefaults, hierarchySaved, kind, id, level);
        // 指標の行の下の「行」の階層の行も、セグメントに値が無ければ隠す
        const codes = tree && settings.segments.hideEmptyAccounts.value ? codesByOrg(tree.root, [...input.facts, ...input.indicatorFacts.filter((f) => isIndicatorLevel(f.code))]) : null;
        // 表に出す月（前年同期を比べるなら 12 か月前も）。「値の無い行を隠す」「0 だけの行を隠す」がどちらも切なら null
        const hideZero = settings.rows.hideZeroRows.value ?? false;
        const shownMonths = settings.rows.hideBlankRows.value || hideZero
            ? new Set(withQuarterKeys(periodColumns.flatMap(p => usedCompares.includes(PRIOR_YEAR) ? [...p.months, ...p.months.map(m => m - 12)] : p.months)))
            : null;
        const shownRefs = [mainRef, ...usedCompares.map(refOf)];
        // 表に出す月に値（0 を数えるなら 0 以外）のある行。facts を絞ったものと、その行のシナリオの数字の両方で見る
        const valuedIn = (facts: Fact[], ownCalc: Calculator, skipZero: boolean) => {
            const months = shownMonths!;
            const inShown = new Set(facts.filter(f => months.has(f.month) && (!skipZero || f.value !== 0 || f.last !== 0)).map(f => f.code));
            return (code: string) => inShown.has(code) && ownCalc.hasValue(code, shownRefs, months, skipZero);
        };
        const allFacts = [...input.facts, ...input.indicatorFacts];
        // 全体（根）で値のある行。「値の無い行を隠す」を切っていれば、セグメントにデータが無くても、全体にある行は空のセルで出す
        // （どの事業も同じ行で並べたい。0 だけの行を隠すが入っていても、データの無い行は 0 だけの行ではない。中継 24、2026-12-14 ユーザー）
        const rootValued = shownMonths && hideZero && !settings.rows.hideBlankRows.value ? valuedIn(allFacts, calc, true) : null;
        const block = (node?: OrgNode): LayoutPlan => {
            const prefix = node ? node.path ?? "\u0000" : "";
            const ownCalc = !node || node === tree?.root ? calc : new Calculator(model, debitFacts.filter(f => containsOrg(node, f.org)));
            const present = node && codes ? codes.get(node.path) ?? new Set<string>() : null;
            const empty = present ? emptyAccountRows(model.display, model.attached, code => present.has(code), model.rows) : new Set<string>();
            // 「行」カードの「値の無い行を隠す」：表に出す月にファクトの無い行を外す（区分・中分類・その他・うちはセグメントの空の行と同じ扱い）
            // 「0 だけの行を隠す」：0 の値は無い値とみなす（科目も指標も）
            if (shownMonths) {
                // 表に出したシナリオ（基準と、使っている比較）の、月ごとに採ったイベントの数字だけを数える。月だけで見ると、表に出していない
                // シナリオ（期初予算など）にだけ値のある行が残った（2026-10-08）
                const own = node ? allFacts.filter(f => containsOrg(node, f.org)) : allFacts;
                const valued = valuedIn(own, ownCalc, hideZero);
                // セグメントのブロックで、データ（0 も）が 1 つも無い行は、全体に値があれば残す（rootValued は「値の無い行を隠す」が切のときだけ）
                const anyData = rootValued && node && node !== tree?.root ? valuedIn(own, ownCalc, false) : null;
                const has = anyData ? (code: string) => valued(code) || (!anyData(code) && rootValued!(code)) : valued;
                for (const code of emptyAccountRows(model.display, model.attached, has, model.rows, true)) empty.add(code);
            }
            // 書式ペインの「セグメントごとに隠す行」：このブロックで隠す行と、その下の行（見た目だけ。値の計算は変えない）
            const hidden = node ? hiddenRowsIn(segmentRowsSaved, node.path ?? ROOT_FOLD, (c) => rowChildren.get(c) ?? [], (c) => model.rows.get(c)?.type === "breakdown") : new Set<string>();
            for (const code of hidden) empty.add(code);
            const shown = model.display.filter(r => !empty.has(r.def.code));
            // 値が無くて行がすべて消えたブロックは全部の行を出すが、隠す行を選んだブロックは出し直さない（選んだ行が全部出てしまった。2026-10-21 ユーザー）
            const full = shown.length || hidden.size ? shown : model.display;
            const values = tableRows(ownCalc, prefix, node?.label ?? null, !node || node === tree?.root, full,
                full.map((): Band[] => []), node?.path ?? null, present ? code => present.has(code) : undefined, new Set());
            return accountPlan(hierarchy.roots, new Map(values.map(r => [r.code, r])), closedIn(prefix),
                (n, level) => options("account", n.row.def.code, level), code => foldKey(prefix, code), `accounts:${prefix}`, String(settings.rows.accountRoot.value.value));
        };
        const orgPlan = (node: OrgNode, level: number): LayoutPlan => {
            const id = node.path ?? ROOT_FOLD;
            const fold = node === tree!.root ? ROOT_FOLD : id;
            // 「セグメント」カードの「合計」を非表示：束ねる根（一番上の段が 2 つ以上）を、合計なしで開いたままにする（畳めない。囲み・分割の形は
            // 根の「展開時の合計」を「なし」にして開いたときと同じ。根を外して子を並べると、囲みが子ごとの別の表に分かれた）
            const noRootTotal = node === tree!.root && node.path === null && dropdownValue(settings.segments.rootTotal, ROOT_TOTAL.on) === ROOT_TOTAL.off;
            const open = node.children.length > 0 && (noRootTotal || (node === tree!.root ? !viewer.openOrgs.includes(ROOT_FOLD) : viewer.openOrgs.includes(id)));
            const opt = noRootTotal ? { ...options("org", id, level), total: "none" as const } : options("org", id, level);
            // 分割は子ごとの表を並べるだけにする（根の帯を残すと、名前の無い帯が上に出た）
            if (noRootTotal && opt.style === "split") return stack(`${id}:children`, node.children.map(n => orgPlan(n, level + 1)), opt.direction);
            const header = { key: `org:${id}`, kind: "org" as const, label: node.label, org: node.path,
                ...(node.children.length && !noRootTotal ? { open, fold } : {}) };
            let content = block(node);
            if (open) {
                const children = stack(`${id}:children`, node.children.map(n => orgPlan(n, level + 1)), opt.style === "split" ? opt.direction : "vertical");
                const aggregate: LayoutPlan = { kind: "frame", key: `${id}:total`, style: opt.style === "split" ? "split" : "plain",
                    header: opt.style === "split" ? { ...header, above: opt.total === "bottom" }
                        : { ...header, key: `${header.key}:total`, open: undefined, fold: undefined }, content };
                // 横積みは親の名前のセルが子の行をまたぐので、開いたときは合計の表を出さない（閉じれば合計の表。科目の横積みと同じ）
                const total = opt.style === "columns" ? "none" : opt.total;
                content = stack(`${id}:content`, total === "none" ? [children] : total === "top" ? [aggregate, children] : [children, aggregate]);
                // 集計帳票がある分割では、その見出しに開閉操作をまとめる。
                if (opt.style === "split" && opt.total !== "none") {
                    aggregate.header = { ...header, above: opt.total === "bottom" };
                    return { ...content, preserveTables: true } as LayoutPlan;
                }
            }
            // 分割で合計なしを開いているあいだは、合計の名前を出さない（囲みの合計なしと同じ。閉じれば名前と合計の表）
            const bare = (open && opt.style === "split" && opt.total === "none") || noRootTotal;
            return { kind: "frame", key: `org:${id}`, style: opt.style, header: bare ? { ...header, hideLabel: true } : header, content };
        };
        layout = tree ? compactOrgBoxes(orgPlan(tree.root, 0)) : block();
        rows.push(...planRows(layout));
    }
    // 長さの基準は、画面に出ている行だけで決める（閉じた中の行の大きい値に合わせると、出ている合計の行のバーが短くなった）
    const visibleCells = new Set(rows.flatMap((row) => row.cells));
    placeBars(barSources.filter((source) => visibleCells.has(source.cell)), dropdownValue(settings.comparison.barScale, BAR_SCALES.table) as BarScale);

    // 最新見込みなどで、同じ四半期の月がほかのシナリオを採ったので足さなかった四半期の値
    for (const ref of [mainRef, ...usedCompares.map(refOf)]) calc.resolution(ref);
    if (calc.skippedQuarters.size > 0) {
        warnings.push(
            `四半期だけの値のうち ${calc.skippedQuarters.size} 件は、同じ四半期の月にほかのシナリオの値があるので足していない（四半期の値は、その四半期の 3 か月がほかのシナリオを使わないときだけ足す）`
        );
    }

    return {
        landing: [],
        title: table.title,
        yearKey: table.starts.map(yearKey).join(","),
        // 単位を行の名前の横に置くときは、表の上には出さない
        // 頭は 1 つ（用語の「単位の見出し」、既定「単位」）。以前は率・時間などの行が混ざると「金額：」にしていたが、値の欄は
        // 台数・人数でも入れられるので金額とは限らない（ユーザー、2026-10-13）。字の付く行（台・%・h）は数字に字が出る
        unitCaption: hasAmountRows && !unitByName && !unitInCell && `${unitDef.unitWord}${currency}` !== "" ? `${words.unit}：${unitDef.unitWord}${currency}` : "",
        mainLabel: label(main),
        compareLabel,
        periods,
        columns,
        rows,
        ...(layout ? { layout } : {}),
        // セグメントは 1 列。見出しは段の名前を並べる（事業部・事業）
        orgColumns: tree && !layout ? [input.orgLevelNames.slice(0, tree.columns).join("・")] : [],
        selectionNodes: input.selection,
        // すべて開くは、どのブロックのどの行も開く（行はブロックごとに覚える）
        folds: foldsOf(
            tree ? toggleablePaths(tree.root) : [],
            tree ? allNodes(tree.root).flatMap((node) => foldableCodes.map((code) => foldKey(node.path ?? "\u0000", code))) : foldableCodes,
            rowsClosedByDefault,
            closedByDefault
        ),
        rowStateKey: rowsClosedByDefault ? "openRows" : "closedRows",
        picks: pickChoices.length > 0 ? { parents: pickChoices, current: viewer.picks } : null,
        periodPicker: noPeriods ? null : {
            years: periodChoices(starts, lastStrong, calendar),
            current: periodColumns.filter((c) => c.kind !== "sum").map(periodIdOf),
            // 合計の列のチェックは保存値で示す（月の列が無くて合計の列が出ていなくても）
            total: table.fromPick ? periodPick!.total : false,
            picked: table.fromPick,
            base: periodBase,
        },
        warnings,
        notice: null,
        truncated: input.truncated,
        format,
        menu,
        scrollStart: dropdownValue(settings.periods.scrollStart, SCROLL_STARTS.start),
        copyButton: settings.table.copyButton.value,
        style,
        twoLines: rows.some((row) => row.cells.some((cell) => cell.sub !== undefined)),
        ...(rows.length > 0 && rows.every((row) => row.code === TOTAL_ACCOUNT) && dropdownValue(settings.rows.totalRow, TOTAL_ROW.auto) === TOTAL_ROW.off
            ? { hideNames: true }
            : {}),
        indicatorSubtotals,
        ...(subtotalsOff.length > 0 ? { indicatorSubtotalsOff: subtotalsOff } : {}),
    };
}

/** 見た目の値（書式ペイン）。文字サイズ（pt）は 6〜40 に収め、色は空なら既定 */
export interface TableStyle {
    fontFamily: string;
    /** 表の上のバーとダイアログの文字サイズ */
    fontSize: number;
    /** 表のすぐ上の年度と単位の文字の色。空なら表の文字と同じ */
    headingColor: string;
    /** 表の中の要素ごとの文字サイズ */
    sizes: typeof DEFAULT_TEXT_SIZES;
    good: string;
    bad: string;
    /** データ バー：数字との配置と、値のバーの色 */
    bars: { place: BarPlace; color: string };
    /** 段ごとの囲みの色（外側から）。深い段は最後の色 */
    bandColors: string[];
    headBackground: string;
    /** 見出しの字の色（背景の明るさで濃い字か白）と、薄い字（列の見出しの 2 行目・単位・組織の列の見出し）の色 */
    headText: string;
    headMuted: string;
    /** 字・副文字・地（テーマの色） */
    text: string;
    muted: string;
    background: string;
    lines: typeof DEFAULT_LINE_COLORS;
    /** 期間のあいだに縦の線を引くか */
    periodLines: boolean;
    /** 集計の列（四半期・半期・通期・累計・合計）の前の区切りを二重線にするか */
    aggregateDouble: boolean;
    /** 最後の計算行の上を二重線にするか（切ると 1 本の線。visual.less の .ft-total-single） */
    totalDouble: boolean;
    /** 「単位：百万円」を置く所 */
    unitPlace: UnitPlace;
    /** 年度（表の題）を左上の角に置くか（既定は表の上） */
    titleInCorner: boolean;
    /** 囲み（区分・中分類の箱）を塗るか、セグメントの箱を塗るか、セグメントの段ごとの色（外側から） */
    bandFill: boolean;
    /** 小計を内訳の下に残すか（subtotalPin.ts） */
    pinSubtotal: boolean;
    /** 区分・中分類の行の数字も太字にするか（既定は計算行の数字だけ太字） */
    boldAggregates: boolean;
    /** 行の高さ（「表全体」カード） */
    rowHeight: RowHeight;
    /** 数字のあとの単位の字の幅を列の中でそろえるか（「数値」カード） */
    alignTails: boolean;
    /** 文字の要素ごとの太さ（各カードの「…の太字」） */
    bold: Record<BoldKey, BoldMode>;
    /** 列の余白（「表全体」カード） */
    columnPadding: ColumnPadding;
    /** うちの行の見せ方：基準の数字をかっこで囲む・灰色にする・「うち」の字を付ける（「行」カードの「うちの行」） */
    breakdown: { brackets: boolean; muted: boolean; tag: boolean };
    segmentFill: boolean;
    segmentColors: string[];
    /** 列の見出しの文字：セグメントの列（横積み）と、行の名前の列 */
    headers: { segment: string; row: string };
    /** 列の見出し（セグメント・行の名前の列）を太字にするか */
    headerBold: { segment: boolean; row: boolean };
}

export type UnitPlace = (typeof UNIT_PLACES)[keyof typeof UNIT_PLACES];

/** 左上のセグメントの列・行の名前の列の見出し（書式ペイン）。値のセルのツールヒントの名前も同じにする */
function headerNames(settings: VisualFormattingSettingsModel): { segment: string; row: string } {
    return {
        segment: (settings.segments.segmentHeader.value ?? "").trim() || "セグメント",
        row: (settings.rows.rowHeader.value ?? "").trim() || "項目",
    };
}

function styleOf(settings: VisualFormattingSettingsModel, themeColors: Theme): TableStyle {
    // 書式ペインの「文字の色」「薄い文字の色」を決めていれば、テーマの字の色の代わりに使う（見出し・塗りの上の字もこの色から選ぶ）
    const theme: Theme = {
        ...themeColors,
        text: settings.table.textColor.value?.value || themeColors.text,
        muted: settings.table.mutedColor.value?.value || themeColors.muted,
    };
    const size = (value: number | undefined, fallback: number) => Math.min(40, Math.max(6, value || fallback));
    const color = (slice: { value: { value: string } | undefined }, fallback: string) => slice.value?.value || fallback;
    const { comparison, periods, rows, segments, table } = settings;
    const headBackground = color(table.headBackground, DEFAULT_HEAD_BACKGROUND);
    return {
        fontFamily: table.fontFamily.value,
        fontSize: size(table.fontSize.value, DEFAULT_HEADING_SIZE),
        headingColor: table.headingColor.value?.value ?? "",
        sizes: {
            org: size(segments.orgSize.value, DEFAULT_TEXT_SIZES.org),
            name: size(rows.nameSize.value, DEFAULT_TEXT_SIZES.name),
            period: size(periods.periodSize.value, DEFAULT_TEXT_SIZES.period),
            column: size(comparison.columnSize.value, DEFAULT_TEXT_SIZES.column),
            compareHead: size(comparison.compareHeadSize.value, DEFAULT_TEXT_SIZES.compareHead),
            main: size(comparison.mainSize.value, DEFAULT_TEXT_SIZES.main),
            compare: size(comparison.compareSize.value, DEFAULT_TEXT_SIZES.compare),
            twoTop: size(comparison.twoTopSize.value, DEFAULT_TEXT_SIZES.twoTop),
            sub: size(comparison.subSize.value, DEFAULT_TEXT_SIZES.sub),
        },
        good: comparison.good.value?.value ?? DEFAULT_GOOD_COLOR,
        bad: comparison.bad.value?.value ?? DEFAULT_BAD_COLOR,
        bandColors: settings.rows.bandColors(),
        headBackground,
        // 見出しの背景を濃くしても字が読めるように、囲みの塗りと同じく明るさで字の色を選ぶ（明るい背景ならテーマの字の色）
        headText: textOn(headBackground, theme),
        headMuted: readableText(headBackground, theme.muted, 4.5),
        // 字・副文字は書式ペインの「表全体」の色（空ならテーマの色）、地はいつもテーマの色
        text: theme.text,
        muted: theme.muted,
        background: theme.background,
        lines: {
            row: color(rows.rowLine, DEFAULT_LINE_COLORS.row),
            subtotal: color(rows.subtotalLine, DEFAULT_LINE_COLORS.subtotal),
            total: color(rows.totalLine, DEFAULT_LINE_COLORS.total),
            head: color(table.headLine, DEFAULT_LINE_COLORS.head),
            block: color(segments.blockLine, DEFAULT_LINE_COLORS.block),
            period: color(periods.periodLine, DEFAULT_LINE_COLORS.period),
            name: color(table.nameLine, DEFAULT_LINE_COLORS.name),
            band: color(rows.bandLine, DEFAULT_LINE_COLORS.band),
            outer: color(table.outerLine, DEFAULT_LINE_COLORS.outer),
        },
        periodLines: periods.periodLines.value,
        aggregateDouble: periods.aggregateDouble.value,
        totalDouble: settings.rows.totalDouble.value,
        unitPlace: unitPlaceOf(dropdownValue(settings.table.unitPlace, UNIT_PLACES.right)),
        titleInCorner: dropdownValue(settings.table.titlePlace, TITLE_PLACES.top) === TITLE_PLACES.corner,
        bandFill: settings.rows.bandFill.value,
        pinSubtotal: settings.rows.pinSubtotal.value,
        boldAggregates: settings.rows.boldAggregates.value,
        rowHeight: rowHeightOf(dropdownValue(settings.table.rowHeight, "normal")),
        alignTails: settings.numbers.alignTails.value,
        bold: Object.fromEntries(BOLD_KEYS.map((key) => {
            // 行の名前と数字の太さは「行」カードの「集計行を太字」1 つで決める（入れれば行の種類で太さを変える、切れば太字にしない）
            // 「行名をすべて太字」「数字をすべて太字」を入れれば、行の種類によらず太字
            if (key === "name" && settings.rows.allNamesBold.value) return [key, "on"];
            if ((key === "main" || key === "compare" || key === "sub") && settings.rows.valueBold.value) return [key, "on"];
            if (key === "name" || key === "main" || key === "compare" || key === "sub") return [key, (settings.rows.totalBold.value ?? true) ? "auto" : "off"];
            const card = {"org":"segments","period":"periods","column":"comparison","compareHead":"comparison"}[key as "org" | "period" | "column" | "compareHead"] as "segments" | "periods" | "comparison";
            const value = dropdownValue((settings[card] as unknown as Record<string, Parameters<typeof dropdownValue>[0]>)[`${key}Bold`], "auto");
            return [key, value === "on" || value === "off" ? value : "auto"];
        })) as Record<BoldKey, BoldMode>,
        columnPadding: columnPaddingOf(dropdownValue(settings.table.columnPadding, "normal")),
        bars: { place: dropdownValue(settings.comparison.barPlace, BAR_PLACES.behind) as BarPlace, color: settings.comparison.barColor.value.value },
        breakdown: { brackets: settings.rows.breakdownBrackets.value, muted: settings.rows.breakdownMuted.value, tag: settings.rows.breakdownTag.value },
        segmentFill: settings.segments.segmentFill.value,
        segmentColors: settings.segments.segmentColors(),
        headers: headerNames(settings),
        headerBold: { segment: settings.segments.segmentHeaderBold.value ?? false, row: settings.rows.rowHeaderBold.value ?? false },
    };
}

/** 薄い字の既定の色（visual.less の #605e5c と同じ） */
/** 塗った所の上の字の色：明るい塗りならテーマの字の色、暗い塗りなら白（contrastingText と同じ明るさの境） */
export function textOn(fill: string, theme: Pick<Theme, "text">): string {
    return contrastingText(fill) === "#FFFFFF" ? "#FFFFFF" : theme.text;
}

function rowHeightOf(value: string): RowHeight {
    return value in ROW_HEIGHTS ? (value as RowHeight) : "normal";
}

function columnPaddingOf(value: string): ColumnPadding {
    return value in COLUMN_PADDINGS ? (value as ColumnPadding) : "normal";
}

function unitPlaceOf(value: string): UnitPlace {
    return value === UNIT_PLACES.corner || value === UNIT_PLACES.name || value === UNIT_PLACES.cell ? value : UNIT_PLACES.right;
}

/** 比・率の上限（倍）。書式ペインは % で、100〜99999 に収める（0 と負の値も 100）。空なら既定 */
function ratioCapOf(settings: VisualFormattingSettingsModel): number {
    const percent = Number(settings.numbers.ratioCap.value);
    return Math.min(99999, Math.max(100, Number.isFinite(percent) ? Math.round(percent) : DEFAULT_RATIO_CAP)) / 100;
}

/** 「その他」の行の名前（まとめた科目の数。組織のブロックでは、その組織にデータのある科目だけを数える） */
function othersNamed(def: RowDef, has: (code: string) => boolean, count = true): RowDef {
    if (def.type !== "others") return def;
    // 件数は「行」カードの「その他の件数を出す」で切れる
    return { ...def, name: count ? `その他（${def.summands.filter((s) => has(s.code)).length}件）` : "その他" };
}

/** 「その他」にまとめた科目の名前（ツールチップ。多ければ先頭だけ） */
const OTHERS_LIST_MAX = 10;
function othersList(def: RowDef, has: (code: string) => boolean, nameOf: (code: string) => string): string {
    const names = def.summands.filter((s) => has(s.code)).map((s) => nameOf(s.code));
    return names.slice(0, OTHERS_LIST_MAX).join("・") + (names.length > OTHERS_LIST_MAX ? ` ほか${names.length - OTHERS_LIST_MAX}件` : "");
}

/** 木のすべての節（根を含む） */
function allNodes(node: OrgNode): OrgNode[] {
    return [node, ...node.children.flatMap(allNodes)];
}

/**
 * すべて開く・すべて閉じるの保存値（行は既定から切り替えた行なので、既定が閉じなら開くときに全部を入れる）。
 * 行を既定で開く表でも、その他・うちにした小計（closedByDefault）は既定で閉じ、「閉じた行」の記録を反転して読むので、開くときに入れ、閉じるときに外す
 */
function foldsOf(orgs: string[], rows: string[], rowsClosedByDefault: boolean, closedByDefault: Set<string>): ViewModel["folds"] {
    if (orgs.length === 0 && rows.length === 0) return null;
    return {
        orgs,
        rows,
        openAll: { openOrgs: orgs, ...(rowsClosedByDefault ? { openRows: rows } : { closedRows: rows.filter((code) => closedByDefault.has(code)) }) },
        closeAll: { openOrgs: [], ...(rowsClosedByDefault ? { openRows: [] } : { closedRows: rows.filter((code) => !closedByDefault.has(code)) }) },
    };
}

/**
 * 指標の挿入位置の選択肢に「〇〇のその他」を足す（見る人が科目を選べる親ごと。見る人が選ぶ前から選べる）。
 * 置く所は、その親の中の行（子・孫）の最後の選択肢の後ろ
 */
export function withOthersPlaces(places: CalcChoices["places"], model: RowModel, parents: PickParent[]): CalcChoices["places"] {
    const result = places.slice();
    for (const parent of parents) {
        const inside = new Set<string>();
        const walk = (code: string) => {
            for (const kid of model.rows.get(code)?.children ?? []) if (!inside.has(kid)) (inside.add(kid), walk(kid));
        };
        for (const account of parent.accounts) (inside.add(account.code), walk(account.code));
        let at = -1;
        result.forEach((p, i) => {
            if (inside.has(p.value)) at = i;
        });
        const choice = { value: OTHERS_KEY + parent.code, displayName: `${parent.name}の最後（その他の後ろ）` };
        if (at < 0) result.push(choice);
        else result.splice(at + 1, 0, choice);
    }
    return result;
}

/** 行別の数値書式の良し悪しの保存値を向きにする。上書きしない（行の向きのまま）なら null */
export function goodOfSaved(value: string | undefined): GoodDirection | null {
    return value === "up" ? 1 : value === "down" ? -1 : value === "neutral" ? 0 : null;
}

/** 書式ペインの「最新見込みの見出し」と文字の欄から、見出しの決まりを作る */
function latestHeaderRuleOf(settings: VisualFormattingSettingsModel, latest: string[], words: Words): LatestHeaderRule {
    const c = settings.comparison;
    const base = { newestFirst: latest, latestLabel: words.latest };
    if (dropdownValue(c.latestHeader, LATEST_HEADERS.scenario) !== LATEST_HEADERS.custom) return base;
    return {
        ...base,
        confirmed: (c.confirmedScenario.value ?? "")
            .split(/[,、]/)
            .map((name) => name.trim())
            .filter((name) => name !== ""),
        confirmedLabel: (c.confirmedLabel.value ?? "").trim(),
        forecastLabel: (c.forecastLabel.value ?? "").trim(),
        months: c.relabelMonths.value,
    };
}

/** 書式の「見出しの書き換え」の決まり。何も無ければ、混ざったときは「最新値」 */
export interface LatestHeaderRule {
    /** シナリオの名前：比較順の大きい順。混ざったときは使ったうち比較順のいちばん前（一番弱い）名前 */
    newestFirst?: string[];
    /** 書き換え：指定したシナリオ。これだけなら confirmedLabel、ほかが入れば forecastLabel */
    confirmed?: string[];
    confirmedLabel?: string;
    forecastLabel?: string;
    /** 月の列も書き換えるか。無ければ書き換える */
    months?: boolean;
    /** 弱い順の名前が決まらないときの名乗り（用語の「最新値」） */
    latestLabel?: string;
}

/**
 * 最新値の列の名乗り：使ったイベントが 1 つならその名前、月か組織でイベントが混ざれば、使ったうち一番弱い（比較順の前の）名前
 * （実績と見通しなら見通し、予定と実績なら予定。2026-10-16 ユーザー決定。それまでの既定は「最新見込み」と名乗った）。
 * 書き換えるなら、指定したシナリオだけの期間はその見出し（空ならそのシナリオの名前）、ほかが入れば別の見出し（空なら一番弱い名前）。
 * month が真で「月の列も書き換える」を切っていれば書き換えない。月ごとの内訳は見出しの点線とツールチップ
 */
export function latestName(used: Map<MonthIndex, string[]> | Set<string>, rule: LatestHeaderRule = {}, month = false): string {
    const all = used instanceof Set ? used : new Set(Array.from(used.values()).flat());
    if (all.size === 0) return "";
    const weakest = () => {
        if (all.size === 1) return Array.from(all)[0];
        return (rule.newestFirst ? [...rule.newestFirst].reverse().find((e) => all.has(e)) : undefined) ?? rule.latestLabel ?? LATEST_LABEL;
    };
    if (rule.confirmed && rule.confirmed.length > 0 && !(month && rule.months === false)) {
        const confirmed = rule.confirmed;
        if (Array.from(all).every((e) => confirmed.includes(e))) return rule.confirmedLabel || (confirmed.find((e) => all.has(e)) ?? "");
        return rule.forecastLabel || weakest();
    }
    return weakest();
}

/** 行の数字の書き方（表ごとの単位を決める）。金額は表の単位で割る行、字の付く数（#,0台）は自前の単位の行 */
export function measureOf(format: RowFormat): NonNullable<TableRow["measure"]> {
    if (format.kind === "amount") return { kind: "amount" };
    const unit = format.kind === "number" ? format.suffix.trim() : "";
    return unit ? { kind: "own", ownUnit: unit } : { kind: "other" };
}

/**
 * 表の右上の単位（左右・縦に分けた表ごと）。金額の行があれば表全体の単位（金額：万円）。金額の行が無く、字の付く行の字が 1 つなら
 * 「一番上の段の行の名前：字」（台数：台）にし、数字からその字を外す（金額の表で数字に「万円」を付けないのと同じ）。どちらでもなければ出さない
 */
export function tableUnitOf(rows: TableRow[], unitCaption: string): { caption: string; strip?: string } {
    if (rows.length === 0) return { caption: unitCaption };
    // 名前は一番上の段のまとまりの行（台数の計）。囲みなしでは子も深さ 0 なので、深さだけで選ぶと最初の機種の名前になった。
    // 開き閉じできる行（子を持つ行）のうち一番浅いもの、無ければ一番浅い行
    const shallowest = (list: TableRow[]) => list.reduce((a, b) => (b.depth < a.depth ? b : a), list[0]);
    const parents = rows.filter((r) => r.fold !== undefined);
    const top = shallowest(parents.length > 0 ? parents : rows);
    const auto = ((): { caption: string; strip?: string } => {
        const valued = rows.filter((r) => r.measure);
        if (valued.length === 0 || valued.some((r) => r.measure!.kind === "amount")) return { caption: unitCaption };
        const units = new Set(valued.flatMap((r) => (r.measure!.kind === "own" ? [r.measure!.ownUnit!] : [])));
        if (units.size !== 1) return { caption: "" };
        const unit = Array.from(units)[0];
        return { caption: `${top.name}：${unit}`, strip: unit };
    })();
    // 書式ペインで書いた右上の見出しがあれば、字だけそれにする（数字の字を外すかは自動と同じ）
    return top.unitCaption ? { ...auto, caption: top.unitCaption } : auto;
}

/**
 * 列の見出しのツールチップを、組織ごとの内訳にする（9月 → 国内事業：実績 / 海外事業：修正予算）。月ごとの内訳（merged）を出すときだけで、
 * 組織が 1 つか、どの組織も同じ内訳なら月ごとの内訳のまま。組織ごとの値は、期間を通して 1 つのイベントならその名前、混ざれば月ごと（4〜8月 実績、9月 修正予算）
 */
export function byOrgItems(merged: TooltipItem[] | undefined, byOrg: Map<string, Map<MonthIndex, string[]>>): TooltipItem[] | undefined {
    if (!merged || byOrg.size <= 1) return merged;
    const summaries = Array.from(byOrg, ([org, used]): TooltipItem => {
        const parts = breakdownItems(used);
        const value = parts ? parts.map((p) => `${p.displayName} ${p.value}`).join("、") : Array.from(used.values())[0]?.join("・") ?? "";
        const label = org.split(ORG_SEPARATOR).map((s) => s || NO_ORG_LABEL).join(" › ");
        return { displayName: label, value };
    }).filter((item) => item.value !== "");
    return new Set(summaries.map((s) => s.value)).size <= 1 ? merged : summaries;
}

/**
 * 月ごとの内訳（4〜5月 → 実績、6月 → 見通し）。expected を渡すと、どの月もそのイベントだけのときに出さない（比較の個々のイベント）。
 * 渡さなければ、1 か月に 1 つのイベントだけで、期間を通して同じなら出さない（最新見込み・前年同期）
 */
export function breakdownItems(used: Map<MonthIndex, string[]> | null, expected?: string): TooltipItem[] | undefined {
    if (!used || used.size === 0) return undefined;
    const entries = Array.from(used.entries()).sort((a, b) => a[0] - b[0]);
    const lists = entries.map(([, events]) => events.join("・"));
    if (expected !== undefined ? lists.every((l) => l === expected) : new Set(lists).size === 1 && entries[0][1].length === 1) return undefined;
    const parts: TooltipItem[] = [];
    let i = 0;
    while (i < entries.length) {
        let j = i;
        while (j + 1 < entries.length && lists[j + 1] === lists[i] && entries[j + 1][0] === entries[j][0] + 1) j++;
        const from = monthOf(entries[i][0]);
        const to = monthOf(entries[j][0]);
        parts.push({ displayName: from === to ? `${from}月` : `${from}〜${to}月`, value: lists[i] });
        i = j + 1;
    }
    return parts;
}

/**
 * 囲み：集計先（小計・見出し）と、その下の行（子・孫・内訳）をひとまとまりにして、左に段ごとの帯を引く。
 * 親の行は帯を横に伸ばして（下囲みなら L 字の底、上囲みなら上の辺）、どの行がまとまりを締めるかを見せる
 */
export function bandsOf(display: DisplayRow[]): Band[][] {
    const bands: Band[][] = display.map((): Band[] => []);
    const position = new Map(display.map((d, i) => [d.def.code, i]));
    const byCode = new Map(display.map((d) => [d.def.code, d.def]));
    // すぐ後ろに続く、自分より深い「うち」の行（親の下に置いた内訳）
    const breakdownsAfter = (index: number, depth: number) => {
        let to = index;
        while (to + 1 < display.length && display[to + 1].def.type === "breakdown" && display[to + 1].depth > depth) to++;
        return to;
    };
    display.forEach(({ def, depth }, index) => {
        // 小計・見出しの行（子のまとまり）と、うちを持つ行を箱にする
        const hasBreakdowns = breakdownsAfter(index, depth) > index;
        if (!hasBreakdowns && (def.children.length === 0 || (def.type !== "subtotal" && def.type !== "heading"))) return;
        // 子孫は、並びの中で自分の前か後ろに続けて置かれている（rows.ts の木の並べ方）。その端から端まで
        let from = index;
        let to = index;
        const walk = (code: string) => {
            for (const child of byCode.get(code)?.children ?? []) {
                const at = position.get(child);
                if (at !== undefined) {
                    from = Math.min(from, at);
                    to = Math.max(to, at);
                }
                walk(child);
            }
        };
        walk(def.code);
        // 最後の子のうちも、このまとまりの箱に入れる
        to = breakdownsAfter(to, depth);
        for (let i = from; i <= to; i++) bands[i].push({ level: depth, head: i === index, first: i === from, last: i === to, afterHead: i === index + 1 });
    });
    bands.forEach((list) => list.sort((a, b) => a.level - b.level));
    return bands;
}

/** 表の「自動」の単位の候補（小さい順）。日本語は 千・万・百万・億・兆、英語は K・M・bn・T */
const TABLE_AUTO_KEYS: Record<string, string[]> = {
    japanese: ["0", "3", "4", "6", "8", "12"],
    standard: ["0", "3", "6", "9", "12"],
};

/**
 * 表の「自動」の単位：一番大きい値が 4 けた以上残る、いちばん大きい単位（77 億なら百万で 7,730）。
 * グラフの自動（数字を小さくまとめる）と違い、表は月の小さな行も読めるよう、けたを残す
 */
export function tableAutoUnitKey(maxAbs: number, notation: string): string {
    const keys = TABLE_AUTO_KEYS[notation === "standard" ? "standard" : "japanese"];
    let chosen = keys[0];
    for (const key of keys) {
        if (maxAbs / Math.pow(10, Number(key)) >= 1000) chosen = key;
    }
    return chosen;
}

/**
 * 比較の列の見出しの 2 行。2 段の列はセルの上下と同じ順に「修正予算差」「修正予算比」と書く（前年同期差・前年同期比）。
 * 率は「修正予算率」（値に + と ▲ が付くので達成率の 101.2% とは見分けられる）。比較の値の列は相手の名前
 */
export function compareHeaderLines(compareLabel: string, view: CompareView, swap: boolean, words: Words = DEFAULT_WORDS): [string, string] {
    const diff = `${compareLabel}${words.diff}`;
    const ratio = `${compareLabel}${words.ratio}`;
    const rate = `${compareLabel}${words.rate}`;
    switch (view) {
        case COMPARE_VIEWS.value:
            return [compareLabel, ""];
        case COMPARE_VIEWS.diff:
            return [diff, ""];
        case COMPARE_VIEWS.ratio:
            return [ratio, ""];
        case COMPARE_VIEWS.rate:
            return [rate, ""];
        default: {
            const second = view === COMPARE_VIEWS.diffRate ? rate : ratio;
            return swap ? [second, diff] : [diff, second];
        }
    }
}

/**
 * 期間の列の並び。items は基準の列と、列 1〜3 の順の比較の列（specs と同じ順）。valueFirst なら、見せ方が値の比較の列を基準の前に出す
 * （予算・実績・予算差の並び）。値の列どうし、差・比・率の列どうしは列 1〜3 の順のまま。見出しとセルを同じ決まりで並べる
 */
export function arrangePeriod<T>(items: T[], specs: ReadonlyArray<{ view: string }>, valueFirst: boolean): T[] {
    if (!valueFirst) return items;
    const [main, ...rest] = items;
    const isValue = (i: number) => specs[i].view === COMPARE_VIEWS.value;
    return [...rest.filter((_, i) => isValue(i)), main, ...rest.filter((_, i) => !isValue(i))];
}

function diffCell(
    main: number | null,
    compare: number | null,
    tone: Tone,
    percentRow: boolean,
    view: CompareView,
    swap: boolean,
    sign: SignOptions,
    cap: number,
    ratioPositive: boolean,
    formatDiffValue: () => string
): Cell {
    const diffText = formatDiffValue();
    // 比率の行の比・率は意味が無い（差のポイントだけ出す。比・率だけの列でも差のポイント）
    if (percentRow || view === COMPARE_VIEWS.diff) return { text: diffText, tone };
    // 比・率だけの列で比・率が出せない（「―」）なら、差の向きの色は付けない（色の意味が「良い・悪い」なので）
    const only = (text: string): Cell => ({ text, tone: text === NOT_AVAILABLE ? null : tone });
    if (view === COMPARE_VIEWS.ratio) return only(formatRatio(main, compare, 1, cap, ratioPositive));
    if (view === COMPARE_VIEWS.rate) return only(formatRate(main, compare, sign, 1, cap));
    const second = view === COMPARE_VIEWS.diffRate ? formatRate(main, compare, sign, 1, cap) : formatRatio(main, compare, 1, cap, ratioPositive);
    if (!second) return { text: diffText, tone };
    return swap ? { text: second, sub: diffText, tone } : { text: diffText, sub: second, tone };
}

/** 比較の相手：値（イベント・最新見込み・前年同期）、値を取る側、名前 */
interface Partner {
    compare: string;
    ref: EventRef;
    label: string;
}

/** 期間の比較の列 1 本：シナリオ、相手、見せ方、列 1〜3 のどれか */
interface CompareColumnSpec {
    compare: string;
    partner: Partner;
    view: CompareView;
    slot: number;
}

/**
 * 期間の名前（見る人の期間ごとの相手の保存）。年月つきで、年度を替えると別の期間になる
 */
export function periodNameOf(period: { kind: PeriodKind; key: string; months: MonthIndex[] }): string {
    return periodIdOf(period);
}

