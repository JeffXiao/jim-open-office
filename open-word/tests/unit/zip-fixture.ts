/**
 * Minimal ZIP package builder for unit tests.
 *
 * Builds stored (uncompressed) entries with local headers, a central
 * directory, and an end-of-central-directory record — just enough for
 * the host's central-directory scanner to walk. CRCs are zero because
 * the scanner deliberately never decompresses or checks them; the
 * engine does that during real parsing. Test data is obviously fake.
 */

export type FixtureEntry = {
    name: string;
    /** Uncompressed size the central directory claims. */
    uncompressedSize?: number;
    /** Actual stored bytes; defaults to a small placeholder. */
    data?: Uint8Array;
    /** General-purpose flags the central directory claims. */
    flags?: number;
};

const encoder = new TextEncoder();

function concat(parts: Uint8Array[]): Uint8Array {
    const total = parts.reduce((sum, part) => sum + part.length, 0);
    const out = new Uint8Array(total);
    let offset = 0;
    for (const part of parts) {
        out.set(part, offset);
        offset += part.length;
    }
    return out;
}

/** Build a ZIP package from fixture entries. */
export function makeZipBytes(entries: FixtureEntry[]): Uint8Array {
    const localParts: Uint8Array[] = [];
    const centralParts: Uint8Array[] = [];
    let localOffset = 0;

    for (const entry of entries) {
        const nameBytes = encoder.encode(entry.name);
        const data = entry.data ?? encoder.encode('<x/>');
        const uncompressedSize = entry.uncompressedSize ?? data.length;

        const local = new DataView(new ArrayBuffer(30));
        local.setUint32(0, 0x04034b50, true);
        local.setUint16(4, 20, true);
        local.setUint16(6, entry.flags ?? 0, true);
        local.setUint32(18, data.length, true);
        local.setUint32(22, uncompressedSize, true);
        local.setUint16(26, nameBytes.length, true);
        localParts.push(new Uint8Array(local.buffer), nameBytes, data);

        const central = new DataView(new ArrayBuffer(46));
        central.setUint32(0, 0x02014b50, true);
        central.setUint16(4, 20, true);
        central.setUint16(6, 20, true);
        central.setUint16(8, entry.flags ?? 0, true);
        central.setUint32(20, data.length, true);
        central.setUint32(24, uncompressedSize, true);
        central.setUint16(28, nameBytes.length, true);
        central.setUint32(42, localOffset, true);
        centralParts.push(new Uint8Array(central.buffer), nameBytes);

        localOffset += 30 + nameBytes.length + data.length;
    }

    const centralBytes = concat(centralParts);
    const eocd = new DataView(new ArrayBuffer(22));
    eocd.setUint32(0, 0x06054b50, true);
    eocd.setUint16(8, entries.length, true);
    eocd.setUint16(10, entries.length, true);
    eocd.setUint32(12, centralBytes.length, true);
    eocd.setUint32(16, localOffset, true);

    return concat([...localParts, centralBytes, new Uint8Array(eocd.buffer)]);
}

/** The two parts every Word package must contain, plus optional extras. */
export function makeDocxBytes(extra: FixtureEntry[] = []): Uint8Array {
    return makeZipBytes([
        { name: '[Content_Types].xml' },
        { name: 'word/document.xml' },
        ...extra,
    ]);
}
