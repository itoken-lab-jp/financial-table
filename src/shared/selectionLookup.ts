/**
 * 選んだ ID（ISelectionId）の中にあるかを引く関数を作る。選んだ ID を 1 つずつ equals で比べると、描くたびに
 * 「点の数 × 選んだ数」になる（「その他」や区切りを押すと、選んだ ID は行の数だけある）。getKey() で同じキーの ID を引き、
 * その中だけを equals で比べる。答えは selected.some((s) => s.equals(id)) と同じ（どちらにもキーがあれば、equals が true なら getKey() も同じ、とみなす）。
 *
 * getKey() が undefined を返す ID もある。Power BI Desktop は、書式ペインでの変更や、ほかのビジュアルのハイライトを解く update のときに、
 * 選択中の ID をキーの無いものに差し替える（equals は前と同じく一致する。2026-12-24、Desktop 2.161.732.0）。
 * どちらかにキーが無ければ、selector の identityIndex の組で候補を絞ってから equals で比べる
 */

/** getKey と equals を持つ ID（ISelectionId） */
export interface KeyedId<T> {
    getKey(): string | undefined;
    equals(other: T): boolean;
    getSelector?(): unknown;
}

/** selector の identityIndex の組（並びによらない）。数字で読めない形なら null（候補を絞れない） */
function identityKeyOf<T extends KeyedId<T>>(id: T): string | null {
    const data = (id.getSelector?.() as { data?: unknown } | null | undefined)?.data;
    if (!Array.isArray(data) || !data.length) return null;
    const indexes = data.map((part) => (part as { identityIndex?: unknown } | null)?.identityIndex);
    return indexes.every((index) => typeof index === "number") ? (indexes as number[]).sort((a, b) => a - b).join(",") : null;
}

function groupBy<T, K>(items: readonly T[], keyOf: (item: T) => K): Map<K, T[]> {
    const groups = new Map<K, T[]>();
    for (const item of items) {
        const key = keyOf(item);
        const group = groups.get(key);
        if (group) group.push(item);
        else groups.set(key, [item]);
    }
    return groups;
}

/** identityIndex の組で引く。組の読めない ID は、いつも候補に入れる */
function identityLookup<T extends KeyedId<T>>(selected: readonly T[]): (id: T) => boolean {
    const groups = groupBy(selected, identityKeyOf);
    const unreadable = groups.get(null) ?? [];
    return (id) => {
        const key = identityKeyOf(id);
        if (key === null) return selected.some((s) => s.equals(id));
        return (groups.get(key) ?? []).some((s) => s.equals(id)) || unreadable.some((s) => s.equals(id));
    };
}

export function selectionLookup<T extends KeyedId<T>>(selected: readonly T[]): (id: T | null | undefined) => boolean {
    const byKey = groupBy(selected, (s) => s.getKey());
    const keyless = byKey.get(undefined);
    const inKeyless = keyless ? identityLookup(keyless) : null;
    // キーの無い ID を引くときだけ要る（selector を選んだ数だけ読むので、要るまで作らない）
    let inAll: ((id: T) => boolean) | null = null;
    return (id) => {
        if (!id) return false;
        const key = id.getKey();
        if (key === undefined) return (inAll ??= identityLookup(selected))(id);
        return (byKey.get(key) ?? []).some((s) => s.equals(id)) || (inKeyless?.(id) ?? false);
    };
}
