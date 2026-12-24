/**
 * 数値のセルのデータ バー（書式ペインの「シナリオの列」カード）。
 *
 * - バーを表示する列は、値（基準・比較の値）と、差・比・率。差と比の 2 段の列は差の大きさ、比・率だけの列は 100% からの増減を表示する
 * - 同じ長さで比べてよいものだけを 1 つの基準（BarSource.scale）にまとめる：値・差・比率の別、期間の種類（月と通期は桁が違う）、単位。
 *   さらに書式ペインの「長さの基準」で、セグメントごと・行ごとに分ける
 * - 単位が混ざる表（金額と人数など）では、表の中心の単位の行だけに表示する。別の単位のバーが縦に並ぶと、長さを比べられると誤解される。
 *   ほかの単位の行は、行別の設定で「表示」を選ぶか、「行ごと」にすると表示する
 * - 0 の位置は、列の種類（値・差・比率）と期間の種類ごとに 1 つ（列の中で縦にそろう。比率の列では、比率の行だけが差のポイントを
 *   表示するが、0 の位置は列のほかの行とそろえる）。マイナスがあれば、その分だけ右に置く
 */
import type { RowFormat } from "./numberFormat";

export const BAR_COLUMNS = { none: "none", main: "main", value: "value", diff: "diff", all: "all" } as const;
export type BarColumns = (typeof BAR_COLUMNS)[keyof typeof BAR_COLUMNS];
export const BAR_PLACES = { beside: "beside", behind: "behind", only: "only" } as const;
export type BarPlace = (typeof BAR_PLACES)[keyof typeof BAR_PLACES];
export const BAR_SCALES = { table: "table", segment: "segment", row: "row" } as const;
export type BarScale = (typeof BAR_SCALES)[keyof typeof BAR_SCALES];
/** 行別の設定（表示・非表示。上書きしない行は表の中心の単位かどうかで決まる） */
export const BAR_ROWS = { on: "on", off: "off" } as const;

/** 100% からの増減がこれを超えたら、バーは端で止める（計画が小さい行の +900% などで、ほかの行のバーが見えなくなるため） */
export const RATIO_LIMIT = 1;

/** 値（基準・比較）・差・比率（比・率だけの列） */
export type BarKind = "value" | "diff" | "ratio";

/** セルのバー：0 の位置と、バーの左端・幅（どれもバーを置く範囲に対する %）。値が 0 のセルは幅 0 で、0 の線だけになる */
export interface DataBar {
    zero: number;
    left: number;
    width: number;
    /** 0 の線を引くか（マイナスのある列） */
    axis: boolean;
}

/** バーを表示しうるセル 1 つ */
export interface BarSource {
    kind: BarKind;
    /** 列の種類。比・率だけの列にある比率の行は、kind が差で、列は比率 */
    column: BarKind;
    value: number;
    /** 期間の種類（月・四半期・通期など） */
    period: string;
    /** 行の単位（unitOf）。比率は単位が無いので、どの行も同じ */
    unit: string;
    /** セグメントのブロックと行 */
    segment: string;
    row: string;
    /** 行別の設定で「表示」を選んだ行 */
    forced: boolean;
    apply: (bar: DataBar) => void;
}

/** 行の単位。同じ単位の行どうしだけ長さを比べる。金額は通貨の字まで見る（表示単位は違っても、元の値で比べる） */
export function unitOf(format: RowFormat, currency: string): string {
    if (format.kind === "amount") return `amount\u0000${currency}`;
    return format.kind === "percent" ? `percent\u0000${format.scale ?? 100}` : `number\u0000${format.prefix.trim()}\u0000${format.suffix.trim()}`;
}

/** 表の中心の単位：金額の行があれば、行の一番多い金額の単位。無ければ、行の一番多い単位（同じ数なら先に出たほう） */
export function mainUnitOf(sources: ReadonlyArray<Pick<BarSource, "unit" | "segment" | "row">>): string | null {
    const rows = new Map<string, Set<string>>();
    for (const s of sources) {
        const known = rows.get(s.unit) ?? new Set<string>();
        rows.set(s.unit, known.add(`${s.segment}\u0001${s.row}`));
    }
    const units = Array.from(rows.keys());
    const amounts = units.filter((u) => u.startsWith("amount\u0000"));
    return (amounts.length > 0 ? amounts : units).reduce<string | null>((best, u) => (best === null || rows.get(u)!.size > rows.get(best)!.size ? u : best), null);
}

const RATIO_UNIT = "ratio";

/** 長さの基準をそろえて、セルごとのバーを決める（表示しないセルには apply を呼ばない） */
export function placeBars(sources: readonly BarSource[], scale: BarScale): void {
    const main = mainUnitOf(sources.filter((s) => s.kind !== "ratio"));
    const shown = sources
        .filter((s) => Number.isFinite(s.value) && (s.kind === "ratio" || scale === BAR_SCALES.row || s.forced || s.unit === main))
        .map((s) => ({
            source: s,
            value: s.kind === "ratio" ? Math.max(-RATIO_LIMIT, Math.min(RATIO_LIMIT, s.value)) : s.value,
            axis: `${s.column}\u0001${s.period}`,
            scale: [s.kind, s.column, s.period, s.kind === "ratio" ? RATIO_UNIT : s.unit, scale === BAR_SCALES.table ? "" : s.segment, scale === BAR_SCALES.row ? s.row : ""].join("\u0001"),
        }));
    // 基準ごとの、マイナス側とプラス側の一番大きい値と、セルの数
    const sides = new Map<string, { axis: string; minus: number; plus: number; count: number }>();
    for (const s of shown) {
        const side = sides.get(s.scale) ?? { axis: s.axis, minus: 0, plus: 0, count: 0 };
        side.count++;
        side.minus = Math.max(side.minus, -s.value);
        side.plus = Math.max(side.plus, s.value);
        sides.set(s.scale, side);
    }
    // 行ごとで、同じ種類の期間が 1 つしか無い列（通期など）は比べる相手が無い（どの行も端まで伸びて、意味の無いバーが並ぶ）ので表示しない
    const alone = (side: { count: number }) => scale === BAR_SCALES.row && side.count < 2;
    // 0 の位置：基準ごとに最大を 1 にそろえてから、列の中で一番マイナスとプラスに伸びるところまで入るように分ける
    const axes = new Map<string, { minus: number; plus: number }>();
    for (const side of sides.values()) {
        const max = Math.max(side.minus, side.plus);
        if (max === 0 || alone(side)) continue;
        const axis = axes.get(side.axis) ?? { minus: 0, plus: 0 };
        axes.set(side.axis, { minus: Math.max(axis.minus, side.minus / max), plus: Math.max(axis.plus, side.plus / max) });
    }
    for (const s of shown) {
        const axis = axes.get(s.axis);
        if (!axis) continue;
        const side = sides.get(s.scale)!;
        if (alone(side)) continue;
        const max = Math.max(side.minus, side.plus);
        const total = axis.minus + axis.plus;
        const zero = (axis.minus / total) * 100;
        const width = max === 0 ? 0 : (Math.abs(s.value) / max / total) * 100;
        s.source.apply({ zero, left: s.value < 0 ? zero - width : zero, width, axis: axis.minus > 0 });
    }
}
