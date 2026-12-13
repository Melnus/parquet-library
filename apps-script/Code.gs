var __defProp = Object.defineProperty;
var __defNormalProp = (obj, key, value) => key in obj ? __defProp(obj, key, { enumerable: true, configurable: true, writable: true, value }) : obj[key] = value;
var __publicField = (obj, key, value) => __defNormalProp(obj, typeof key !== "symbol" ? key + "" : key, value);
var window = this;
var atob = function(b) {
  var c = Utilities.base64Decode(b);
  return c.map(function(x) {
    return String.fromCharCode(x < 0 ? x + 256 : x);
  }).join("");
};
var btoa = function(b) {
  return Utilities.base64Encode(b);
};
function TextDecoder() {
  this.decode = function(bytes) {
    return Utilities.newBlob(Array.from(bytes)).getDataAsString("UTF-8");
  };
}
;
function TextEncoder() {
  this.encode = function(str) {
    return new Uint8Array(Utilities.newBlob(str).getBytes().map(function(x) {
      return x < 0 ? x + 256 : x;
    }));
  };
}
;
function onOpen() {
  SpreadsheetApp.getUi().createMenu("office2parquet").addItem("Export sheet as Parquet to Drive", "o2pExport").addToUi();
}
function o2pExport() {
  var sheet = SpreadsheetApp.getActiveSheet();
  var values = sheet.getDataRange().getDisplayValues();
  var table = INOUT.tableFromCsv(values.map(function(r) {
    return r.join("	");
  }).join("\n"), true);
  var out = INOUT.writeParquet(table);
  var blob = Utilities.newBlob(Array.from(new Uint8Array(out.buffer)), "application/octet-stream", sheet.getName() + ".parquet");
  var file = DriveApp.createFile(blob);
  SpreadsheetApp.getUi().alert("Saved to Drive: " + file.getName());
}
(() => {
  var _a2;
  var qe = ["BOOLEAN", "INT32", "INT64", "INT96", "FLOAT", "DOUBLE", "BYTE_ARRAY", "FIXED_LEN_BYTE_ARRAY"], Z = ["PLAIN", "GROUP_VAR_INT", "PLAIN_DICTIONARY", "RLE", "BIT_PACKED", "DELTA_BINARY_PACKED", "DELTA_LENGTH_BYTE_ARRAY", "DELTA_BYTE_ARRAY", "RLE_DICTIONARY", "BYTE_STREAM_SPLIT", "ALP"], Ut = ["REQUIRED", "OPTIONAL", "REPEATED"], Ct = ["UTF8", "MAP", "MAP_KEY_VALUE", "LIST", "ENUM", "DECIMAL", "DATE", "TIME_MILLIS", "TIME_MICROS", "TIMESTAMP_MILLIS", "TIMESTAMP_MICROS", "UINT_8", "UINT_16", "UINT_32", "UINT_64", "INT_8", "INT_16", "INT_32", "INT_64", "JSON", "BSON", "INTERVAL"], St = ["UNCOMPRESSED", "SNAPPY", "GZIP", "LZO", "BROTLI", "LZ4", "ZSTD", "LZ4_RAW"], Te = ["DATA_PAGE", "INDEX_PAGE", "DICTIONARY_PAGE", "DATA_PAGE_V2"], _t = ["UNORDERED", "ASCENDING", "DESCENDING"], Rt = ["SPHERICAL", "VINCENTY", "THOMAS", "ANDOYER", "KARNEY"];
  function Ot(e) {
    let t = Nt(e);
    if (t.type === 1) return { type: "Point", coordinates: hn(e, t) };
    if (t.type === 2) return { type: "LineString", coordinates: gn(e, t) };
    if (t.type === 3) return { type: "Polygon", coordinates: Br(e, t) };
    if (t.type === 4) {
      let n = [];
      for (let r = 0; r < t.count; r++) n.push(hn(e, Nt(e)));
      return { type: "MultiPoint", coordinates: n };
    } else if (t.type === 5) {
      let n = [];
      for (let r = 0; r < t.count; r++) n.push(gn(e, Nt(e)));
      return { type: "MultiLineString", coordinates: n };
    } else if (t.type === 6) {
      let n = [];
      for (let r = 0; r < t.count; r++) n.push(Br(e, Nt(e)));
      return { type: "MultiPolygon", coordinates: n };
    } else if (t.type === 7) {
      let n = [];
      for (let r = 0; r < t.count; r++) n.push(Ot(e));
      return { type: "GeometryCollection", geometries: n };
    } else throw new Error(`Unsupported geometry type: ${t.type}`);
  }
  function Nt(e) {
    let { view: t } = e, n = t.getUint8(e.offset++) === 1, r = t.getUint32(e.offset, n);
    e.offset += 4;
    let i = r % 1e3, o = Math.floor(r / 1e3), s = 0;
    i > 1 && i <= 7 && (s = t.getUint32(e.offset, n), e.offset += 4);
    let f = 2;
    return o && f++, o === 3 && f++, { littleEndian: n, type: i, dim: f, count: s };
  }
  function hn(e, t) {
    let n = [];
    for (let r = 0; r < t.dim; r++) {
      let i = e.view.getFloat64(e.offset, t.littleEndian);
      e.offset += 8, n.push(i);
    }
    return n;
  }
  function gn(e, t) {
    let n = [];
    for (let r = 0; r < t.count; r++) n.push(hn(e, t));
    return n;
  }
  function Br(e, t) {
    let { view: n } = e, r = [];
    for (let i = 0; i < t.count; i++) {
      let o = n.getUint32(e.offset, t.littleEndian);
      e.offset += 4, r.push(gn(e, { ...t, count: o }));
    }
    return r;
  }
  var is = new TextDecoder("utf-8", { ignoreBOM: true }), os = new TextDecoder();
  function xr(e, t) {
    let n = e / t;
    return e % t < /* @__PURE__ */ BigInt("0") ? n - /* @__PURE__ */ BigInt("1") : n;
  }
  var ye = { timestampFromMilliseconds(e) {
    return new Date(Number(e));
  }, timestampFromMicroseconds(e) {
    return new Date(Number(xr(e, /* @__PURE__ */ BigInt("1000"))));
  }, timestampFromNanoseconds(e) {
    return new Date(Number(xr(e, /* @__PURE__ */ BigInt("1000000"))));
  }, dateFromDays(e) {
    return new Date(e * 864e5);
  }, stringFromBytes(e) {
    return e && is.decode(e);
  }, jsonFromBytes(e) {
    return e && JSON.parse(os.decode(e));
  }, geometryFromBytes(e) {
    return e && Ot({ view: new DataView(e.buffer, e.byteOffset, e.byteLength), offset: 0 });
  }, geographyFromBytes(e) {
    return e && Ot({ view: new DataView(e.buffer, e.byteOffset, e.byteLength), offset: 0 });
  }, uuidFromBytes(e) {
    if (!e) return;
    let t = Array.from(e, (n) => n.toString(16).padStart(2, "0")).join("");
    return t.slice(0, 8) + "-" + t.slice(8, 12) + "-" + t.slice(12, 16) + "-" + t.slice(16, 20) + "-" + t.slice(20, 32);
  } };
  function mn(e, t, n, r) {
    if (t && n.endsWith("_DICTIONARY")) {
      let i = e;
      e instanceof Uint8Array && !(t instanceof Uint8Array) && (i = new t.constructor(e.length));
      for (let o = 0; o < e.length; o++) i[o] = t[e[o]];
      return i;
    } else return yn(e, r);
  }
  function yn(e, t) {
    var _a3, _b;
    let { element: n, parsers: r, utf8: i = true, schemaPath: o } = t, { type: s, converted_type: f, logical_type: c } = n, a = n.repetition_type !== "REQUIRED";
    if (s === "BYTE_ARRAY" && n.name === "inline" && ((_b = (_a3 = o == null ? void 0 : o.at(-2)) == null ? void 0 : _a3.element.logical_type) == null ? void 0 : _b.type) === "FILE" || (o == null ? void 0 : o.some((l) => {
      var _a4;
      return ((_a4 = l.element.logical_type) == null ? void 0 : _a4.type) === "VARIANT";
    })) && s === "BYTE_ARRAY" && f !== "UTF8" && (c == null ? void 0 : c.type) !== "STRING") return e;
    if (f === "DECIMAL") {
      let l = n.scale || 0, d = 10 ** l, A = new Array(e.length);
      for (let p = 0; p < A.length; p++) e[p] instanceof Uint8Array ? A[p] = l > 308 ? rt(e[p]) * 10 ** -l : rt(e[p]) / d : A[p] = Number(e[p]) / d;
      return A;
    }
    if (!f && s === "INT96") return Array.from(e).map((l) => r.timestampFromNanoseconds(ss(l)));
    if (f === "DATE") return Array.from(e).map((l) => r.dateFromDays(l));
    if (f === "TIMESTAMP_MILLIS") return Array.from(e).map((l) => r.timestampFromMilliseconds(l));
    if (f === "TIMESTAMP_MICROS") return Array.from(e).map((l) => r.timestampFromMicroseconds(l));
    if (f === "JSON") return e.map((l) => r.jsonFromBytes(l));
    if (f === "BSON") throw new Error("parquet bson not supported");
    if (f === "INTERVAL") throw new Error("parquet interval not supported");
    if ((c == null ? void 0 : c.type) === "GEOMETRY") return e.map((l) => r.geometryFromBytes(l));
    if ((c == null ? void 0 : c.type) === "GEOGRAPHY") return e.map((l) => r.geographyFromBytes(l));
    if ((c == null ? void 0 : c.type) === "UUID") return e.map((l) => r.uuidFromBytes(l));
    if (f === "UTF8" || (c == null ? void 0 : c.type) === "STRING" || i && s === "BYTE_ARRAY") return e.map((l) => r.stringFromBytes(l));
    if (f === "UINT_64" || (c == null ? void 0 : c.type) === "INTEGER" && c.bitWidth === 64 && !c.isSigned) {
      if (e instanceof BigInt64Array) return new BigUint64Array(e.buffer, e.byteOffset, e.length);
      let l = a ? new Array(e.length) : new BigUint64Array(e.length);
      for (let d = 0; d < l.length; d++) l[d] = e[d];
      return l;
    }
    if (f === "UINT_32" || (c == null ? void 0 : c.type) === "INTEGER" && c.bitWidth === 32 && !c.isSigned) {
      if (e instanceof Int32Array) return new Uint32Array(e.buffer, e.byteOffset, e.length);
      let l = a ? new Array(e.length) : new Uint32Array(e.length);
      for (let d = 0; d < l.length; d++) l[d] = e[d] < 0 ? 4294967296 + e[d] : e[d];
      return l;
    }
    if ((c == null ? void 0 : c.type) === "FLOAT16") return Array.from(e).map(wn);
    if ((c == null ? void 0 : c.type) === "TIMESTAMP") {
      let { unit: l } = c, d = r.timestampFromMilliseconds;
      l === "MICROS" && (d = r.timestampFromMicroseconds), l === "NANOS" && (d = r.timestampFromNanoseconds);
      let A = new Array(e.length);
      for (let p = 0; p < A.length; p++) A[p] = d(e[p]);
      return A;
    }
    return e;
  }
  function rt(e) {
    if (!e.length) return 0;
    let t = /* @__PURE__ */ BigInt("0");
    for (let r of e) t = t * /* @__PURE__ */ BigInt("256") + BigInt(r);
    let n = e.length * 8;
    return t >= /* @__PURE__ */ BigInt("2") ** BigInt(n - 1) && (t -= /* @__PURE__ */ BigInt("2") ** BigInt(n)), Number(t);
  }
  function ss(e) {
    let t = (e >> /* @__PURE__ */ BigInt("64")) - /* @__PURE__ */ BigInt("2440588"), n = e & /* @__PURE__ */ BigInt("0xffffffffffffffff");
    return t * /* @__PURE__ */ BigInt("86400000000000") + n;
  }
  function wn(e) {
    if (!e) return;
    let t = e[1] << 8 | e[0], n = t >> 15 ? -1 : 1, r = t >> 10 & 31, i = t & 1023;
    return r === 0 ? n * 2 ** -14 * (i / 1024) : r === 31 ? i ? NaN : n * (1 / 0) : n * 2 ** (r - 15) * (1 + i / 1024);
  }
  function br(e, t, n) {
    let r = e[t], i = [], o = 1;
    if (r.num_children) for (; i.length < r.num_children; ) {
      let s = e[t + o], f = br(e, t + o, [...n, s.name]);
      o += f.count, i.push(f);
    }
    return { count: o, element: r, children: i, path: n };
  }
  function Lr(e, t) {
    return In(br(e, 0, []), t);
  }
  function In(e, t) {
    let n = [e];
    for (let r of t) {
      let i = e.children.find((o) => o.element.name === r);
      if (!i) throw new Error(`parquet schema element not found: ${t}`);
      n.push(i), e = i;
    }
    return n;
  }
  function Pt(e) {
    let t = [];
    function n(r) {
      if (r.children.length) for (let i of r.children) n(i);
      else t.push(r.path.join("."));
    }
    return n(e), t;
  }
  function En(e) {
    let t = 0;
    for (let { element: n } of e) n.repetition_type === "REPEATED" && t++;
    return t;
  }
  function Ue(e) {
    let t = 0;
    for (let { element: n } of e.slice(1)) n.repetition_type !== "REQUIRED" && t++;
    return t;
  }
  function it(e) {
    if (!e || e.element.converted_type !== "LIST" || e.children.length > 1) return false;
    let t = e.children[0];
    return !(t.children.length > 1 || t.element.repetition_type !== "REPEATED");
  }
  function Ve(e) {
    var _a3, _b;
    if (!e || e.element.converted_type !== "MAP" || e.children.length > 1) return false;
    let t = e.children[0];
    return !(t.children.length !== 2 || t.element.repetition_type !== "REPEATED" || ((_a3 = t.children.find((i) => i.element.name === "key")) == null ? void 0 : _a3.element.repetition_type) === "REPEATED" || ((_b = t.children.find((i) => i.element.name === "value")) == null ? void 0 : _b.element.repetition_type) === "REPEATED");
  }
  function Ce(e) {
    if (e.length !== 2) return false;
    let [, t] = e;
    return !(t.element.repetition_type === "REPEATED" || t.children.length);
  }
  var Tr = [];
  for (let e = 0; e < 32; e++) Tr.push(`field_${e}`);
  function de(e) {
    var _a3;
    let t = {}, n = 0;
    for (; ; ) {
      if (e.offset >= e.view.byteLength) throw new Error("thrift struct ended without STOP");
      let r = e.view.getUint8(e.offset++), i = r & 15;
      if (i === 0) break;
      let o = r >> 4;
      n = o ? n + o : Ur(e), t[(_a3 = Tr[n]) != null ? _a3 : `field_${n}`] = Bn(e, i);
    }
    return t;
  }
  function Bn(e, t) {
    switch (t) {
      case 1:
        return true;
      case 2:
        return false;
      case 3:
        return e.view.getInt8(e.offset++);
      case 4:
      case 5:
        return Ur(e);
      case 6:
        return Ft(e);
      case 7: {
        let n = e.view.getFloat64(e.offset, true);
        return e.offset += 8, n;
      }
      case 8: {
        let n = ie(e);
        if (e.offset + n > e.view.byteLength) throw new Error(`thrift binary length ${n} exceeds remaining ${e.view.byteLength - e.offset} bytes`);
        let r = new Uint8Array(e.view.buffer, e.view.byteOffset + e.offset, n);
        return e.offset += n, r;
      }
      case 9: {
        let n = e.view.getUint8(e.offset++), r = n & 15, i = n >> 4;
        i === 15 && (i = ie(e));
        let o = r === 1 || r === 2, s = new Array(i);
        for (let f = 0; f < i; f++) s[f] = o ? Bn(e, 3) === 1 : Bn(e, r);
        return s;
      }
      case 12:
        return de(e);
      default:
        throw new Error(`thrift unhandled type: ${t}`);
    }
  }
  function ie(e) {
    let t = 0, n = 0;
    for (; ; ) {
      let r = e.view.getUint8(e.offset++);
      if (t |= (r & 127) << n, !(r & 128)) return t;
      n += 7;
    }
  }
  function Ur(e) {
    let t = ie(e);
    return t >>> 1 ^ -(t & 1);
  }
  function Ft(e) {
    let { view: t } = e, n = 0, r = 0;
    for (; r < 28; ) {
      let s = t.getUint8(e.offset++);
      if (n |= (s & 127) << r, !(s & 128)) return BigInt(n >>> 1 ^ -(n & 1));
      r += 7;
    }
    let i = BigInt(n), o = /* @__PURE__ */ BigInt("28");
    for (; ; ) {
      let s = t.getUint8(e.offset++);
      if (i |= BigInt(s & 127) << o, !(s & 128)) break;
      o += /* @__PURE__ */ BigInt("7");
    }
    return i >> /* @__PURE__ */ BigInt("1") ^ -(i & /* @__PURE__ */ BigInt("1"));
  }
  function Cr(e, t) {
    var _a3, _b, _c, _d, _e2, _f2, _g;
    let n = /* @__PURE__ */ new Map(), r = (_a3 = t == null ? void 0 : t.find(({ key: o }) => o === "geo")) == null ? void 0 : _a3.value, i = (_c = r && ((_b = JSON.parse(r)) == null ? void 0 : _b.columns)) != null ? _c : {};
    for (let [o, s] of Object.entries(i)) {
      if (s.encoding !== "WKB") continue;
      let f = s.edges === "spherical" ? "GEOGRAPHY" : "GEOMETRY", c = (_g = (_d = s.crs) == null ? void 0 : _d.id) != null ? _g : (_f2 = (_e2 = s.crs) == null ? void 0 : _e2.ids) == null ? void 0 : _f2[0], a = c ? `${c.authority}:${c.code.toString()}` : void 0;
      n.set(o, { type: f, crs: a });
    }
    for (let o = 1; o < e.length; o++) {
      let { logical_type: s, name: f, num_children: c, type: a } = e[o];
      if (c) {
        o += c;
        continue;
      }
      a === "BYTE_ARRAY" && !s && (e[o].logical_type = n.get(f));
    }
  }
  var fs = 1 << 19, as = new TextDecoder("utf-8", { ignoreBOM: true });
  function pe(e) {
    return e && as.decode(e);
  }
  async function st(e, { parsers: t, initialFetchSize: n = fs, geoparquet: r = true } = {}) {
    if (!e || !(e.byteLength >= 0)) throw new Error("parquet expected AsyncBuffer");
    let i = Math.max(0, e.byteLength - n), o = await e.slice(i, e.byteLength), s = new DataView(o);
    if (s.getUint32(o.byteLength - 4, true) !== 827474256) throw new Error("parquet file invalid (footer != PAR1)");
    let f = s.getUint32(o.byteLength - 8, true);
    if (f > e.byteLength - 8) throw new Error(`parquet metadata length ${f} exceeds available buffer ${e.byteLength - 8}`);
    if (f + 8 > n) {
      let c = e.byteLength - f - 8, a = await e.slice(c, i), u = new ArrayBuffer(f + 8), l = new Uint8Array(u);
      return l.set(new Uint8Array(a)), l.set(new Uint8Array(o), i - c), ot(u, { parsers: t, geoparquet: r });
    } else return ot(o, { parsers: t, geoparquet: r });
  }
  function ot(e, { parsers: t, geoparquet: n = true } = {}) {
    var _a3;
    let r;
    if (e instanceof ArrayBuffer) r = new DataView(e);
    else if (e instanceof Uint8Array) r = new DataView(e.buffer, e.byteOffset, e.byteLength);
    else throw new Error("parquet expected ArrayBuffer or Uint8Array");
    let i = { ...ye, ...t };
    if (r.byteLength < 8) throw new Error("parquet file is too short");
    if (r.getUint32(r.byteLength - 4, true) !== 827474256) throw new Error("parquet file invalid (footer != PAR1)");
    let o = r.byteLength - 8, s = r.getUint32(o, true);
    if (s > r.byteLength - 8) throw new Error(`parquet metadata length ${s} exceeds available buffer ${r.byteLength - 8}`);
    let f = o - s, a = de({ view: r, offset: f }), u = a.field_1, l = a.field_2.map((y) => ({ type: qe[y.field_1], type_length: y.field_2, repetition_type: Ut[y.field_3], name: pe(y.field_4), num_children: y.field_5, converted_type: Ct[y.field_6], scale: y.field_7, precision: y.field_8, field_id: y.field_9, logical_type: cs(y.field_10) })), d = l.filter((y) => y.type), A = a.field_3, p = a.field_4.map((y) => {
      var _a4;
      return { columns: y.field_1.map((g, I) => {
        var _a5, _b, _c;
        return { file_path: pe(g.field_1), file_offset: g.field_2, meta_data: g.field_3 && { type: qe[g.field_3.field_1], encodings: (_a5 = g.field_3.field_2) == null ? void 0 : _a5.map((x) => Z[x]), path_in_schema: g.field_3.field_3.map(pe), codec: St[g.field_3.field_4], num_values: g.field_3.field_5, total_uncompressed_size: g.field_3.field_6, total_compressed_size: g.field_3.field_7, key_value_metadata: (_b = g.field_3.field_8) == null ? void 0 : _b.map((x) => ({ key: pe(x.field_1), value: pe(x.field_2) })), data_page_offset: g.field_3.field_9, index_page_offset: g.field_3.field_10, dictionary_page_offset: g.field_3.field_11, statistics: ls(g.field_3.field_12, d[I], i), encoding_stats: (_c = g.field_3.field_13) == null ? void 0 : _c.map((x) => ({ page_type: Te[x.field_1], encoding: Z[x.field_2], count: x.field_3 })), bloom_filter_offset: g.field_3.field_14, bloom_filter_length: g.field_3.field_15, size_statistics: g.field_3.field_16 && { unencoded_byte_array_data_bytes: g.field_3.field_16.field_1, repetition_level_histogram: g.field_3.field_16.field_2, definition_level_histogram: g.field_3.field_16.field_3 }, geospatial_statistics: g.field_3.field_17 && { bbox: g.field_3.field_17.field_1 && { xmin: g.field_3.field_17.field_1.field_1, xmax: g.field_3.field_17.field_1.field_2, ymin: g.field_3.field_17.field_1.field_3, ymax: g.field_3.field_17.field_1.field_4, zmin: g.field_3.field_17.field_1.field_5, zmax: g.field_3.field_17.field_1.field_6, mmin: g.field_3.field_17.field_1.field_7, mmax: g.field_3.field_17.field_1.field_8 }, geospatial_types: g.field_3.field_17.field_2 } }, offset_index_offset: g.field_4, offset_index_length: g.field_5, column_index_offset: g.field_6, column_index_length: g.field_7, crypto_metadata: g.field_8, encrypted_column_metadata: g.field_9 };
      }), total_byte_size: y.field_2, num_rows: y.field_3, sorting_columns: (_a4 = y.field_4) == null ? void 0 : _a4.map((g) => ({ column_idx: g.field_1, descending: g.field_2, nulls_first: g.field_3 })), file_offset: y.field_5, total_compressed_size: y.field_6, ordinal: y.field_7 };
    }), m = (_a3 = a.field_5) == null ? void 0 : _a3.map((y) => ({ key: pe(y.field_1), value: pe(y.field_2) })), h = pe(a.field_6);
    return n && Cr(l, m), { version: u, schema: l, num_rows: A, row_groups: p, key_value_metadata: m, created_by: h, metadata_length: s };
  }
  function oe({ schema: e }) {
    return Lr(e, [])[0];
  }
  function cs(e) {
    return (e == null ? void 0 : e.field_1) ? { type: "STRING" } : (e == null ? void 0 : e.field_2) ? { type: "MAP" } : (e == null ? void 0 : e.field_3) ? { type: "LIST" } : (e == null ? void 0 : e.field_4) ? { type: "ENUM" } : (e == null ? void 0 : e.field_5) ? { type: "DECIMAL", scale: e.field_5.field_1, precision: e.field_5.field_2 } : (e == null ? void 0 : e.field_6) ? { type: "DATE" } : (e == null ? void 0 : e.field_7) ? { type: "TIME", isAdjustedToUTC: e.field_7.field_1, unit: Sr(e.field_7.field_2) } : (e == null ? void 0 : e.field_8) ? { type: "TIMESTAMP", isAdjustedToUTC: e.field_8.field_1, unit: Sr(e.field_8.field_2) } : (e == null ? void 0 : e.field_10) ? { type: "INTEGER", bitWidth: e.field_10.field_1, isSigned: e.field_10.field_2 } : (e == null ? void 0 : e.field_11) ? { type: "NULL" } : (e == null ? void 0 : e.field_12) ? { type: "JSON" } : (e == null ? void 0 : e.field_13) ? { type: "BSON" } : (e == null ? void 0 : e.field_14) ? { type: "UUID" } : (e == null ? void 0 : e.field_15) ? { type: "FLOAT16" } : (e == null ? void 0 : e.field_16) ? { type: "VARIANT", specification_version: e.field_16.field_1 } : (e == null ? void 0 : e.field_17) ? { type: "GEOMETRY", crs: pe(e.field_17.field_1) } : (e == null ? void 0 : e.field_18) ? { type: "GEOGRAPHY", crs: pe(e.field_18.field_1), algorithm: Rt[e.field_18.field_2] } : (e == null ? void 0 : e.field_19) ? { type: "FILE" } : e;
  }
  function Sr(e) {
    if (e.field_1) return "MILLIS";
    if (e.field_2) return "MICROS";
    if (e.field_3) return "NANOS";
    throw new Error("parquet time unit required");
  }
  function ls(e, t, n) {
    return e && { max: Fe(e.field_1, t, n), min: Fe(e.field_2, t, n), null_count: e.field_3, distinct_count: e.field_4, max_value: Fe(e.field_5, t, n), min_value: Fe(e.field_6, t, n), is_max_value_exact: e.field_7, is_min_value_exact: e.field_8 };
  }
  function Fe(e, t, n) {
    let { type: r, converted_type: i, logical_type: o } = t;
    if (e === void 0) return e;
    if (r === "BOOLEAN") return e[0] === 1;
    if (r === "BYTE_ARRAY") return n.stringFromBytes(e);
    let s = new DataView(e.buffer, e.byteOffset, e.byteLength);
    if (r === "FLOAT" && s.byteLength === 4) return s.getFloat32(0, true);
    if (r === "DOUBLE" && s.byteLength === 8) return s.getFloat64(0, true);
    if (r === "INT32" && i === "DECIMAL" && s.byteLength === 4) return s.getInt32(0, true) / 10 ** (t.scale || 0);
    if (r === "INT64" && i === "DECIMAL" && s.byteLength === 8) return Number(s.getBigInt64(0, true)) / 10 ** (t.scale || 0);
    if (r === "INT32" && i === "DATE") return n.dateFromDays(s.getInt32(0, true));
    if (r === "INT64" && i === "TIMESTAMP_MILLIS") return n.timestampFromMilliseconds(s.getBigInt64(0, true));
    if (r === "INT64" && i === "TIMESTAMP_MICROS") return n.timestampFromMicroseconds(s.getBigInt64(0, true));
    if (r === "INT64" && (o == null ? void 0 : o.type) === "TIMESTAMP" && (o == null ? void 0 : o.unit) === "NANOS") return n.timestampFromNanoseconds(s.getBigInt64(0, true));
    if (r === "INT64" && (o == null ? void 0 : o.type) === "TIMESTAMP" && (o == null ? void 0 : o.unit) === "MICROS") return n.timestampFromMicroseconds(s.getBigInt64(0, true));
    if (r === "INT64" && (o == null ? void 0 : o.type) === "TIMESTAMP") return n.timestampFromMilliseconds(s.getBigInt64(0, true));
    let f = (i == null ? void 0 : i.startsWith("UINT_")) || (o == null ? void 0 : o.type) === "INTEGER" && !o.isSigned;
    if (r === "INT32" && f && s.byteLength === 4) return s.getUint32(0, true);
    if (r === "INT64" && f && s.byteLength === 8) return s.getBigUint64(0, true);
    if (r === "INT32" && s.byteLength === 4) return s.getInt32(0, true);
    if (r === "INT64" && s.byteLength === 8) return s.getBigInt64(0, true);
    if (i === "DECIMAL") {
      let c = t.scale || 0;
      return c > 308 ? rt(e) * 10 ** -c : rt(e) / 10 ** c;
    }
    return (o == null ? void 0 : o.type) === "FLOAT16" ? wn(e) : (o == null ? void 0 : o.type) === "UUID" ? n.uuidFromBytes(e) : e;
  }
  function _r(e, t, n = void 0) {
    let r = { ...ye, ...n }, i = de(e);
    return { null_pages: i.field_1, min_values: i.field_2.map((o) => Fe(o, t, r)), max_values: i.field_3.map((o) => Fe(o, t, r)), boundary_order: _t[i.field_4], null_counts: i.field_5, repetition_level_histograms: i.field_6, definition_level_histograms: i.field_7 };
  }
  function ft(e) {
    let t = de(e);
    return { page_locations: t.field_1.map((n) => ({ offset: n.field_1, compressed_page_size: n.field_2, first_row_index: n.field_3 })), unencoded_byte_array_data_bytes: t.field_2 };
  }
  var j = /* @__PURE__ */ BigInt("0xffffffffffffffff"), Me = /* @__PURE__ */ BigInt("0x9e3779b185ebca87"), at = /* @__PURE__ */ BigInt("0xc2b2ae3d27d4eb4f"), Rr = /* @__PURE__ */ BigInt("0x165667b19e3779f9"), Or = /* @__PURE__ */ BigInt("0x85ebca77c2b2ae63"), Nr = /* @__PURE__ */ BigInt("0x27d4eb2f165667c5");
  function Se(e, t) {
    return (e << t | e >> /* @__PURE__ */ BigInt("64") - t) & j;
  }
  function Ge(e, t) {
    return e = e + t * at & j, e = Se(e, /* @__PURE__ */ BigInt("31")), e * Me & j;
  }
  function Mt(e, t) {
    return e ^= Ge(/* @__PURE__ */ BigInt("0"), t), e * Me + Or & j;
  }
  function we(e, t = /* @__PURE__ */ BigInt("0")) {
    let n = new DataView(e.buffer, e.byteOffset, e.byteLength), r = e.byteLength, i = 0, o;
    if (r >= 32) {
      let s = t + Me + at & j, f = t + at & j, c = t, a = t - Me & j;
      for (; i + 32 <= r; ) s = Ge(s, n.getBigUint64(i, true)), i += 8, f = Ge(f, n.getBigUint64(i, true)), i += 8, c = Ge(c, n.getBigUint64(i, true)), i += 8, a = Ge(a, n.getBigUint64(i, true)), i += 8;
      o = Se(s, /* @__PURE__ */ BigInt("1")) + Se(f, /* @__PURE__ */ BigInt("7")) + Se(c, /* @__PURE__ */ BigInt("12")) + Se(a, /* @__PURE__ */ BigInt("18")) & j, o = Mt(o, s), o = Mt(o, f), o = Mt(o, c), o = Mt(o, a);
    } else o = t + Nr & j;
    for (o = o + BigInt(r) & j; i + 8 <= r; ) o ^= Ge(/* @__PURE__ */ BigInt("0"), n.getBigUint64(i, true)), o = Se(o, /* @__PURE__ */ BigInt("27")) * Me + Or & j, i += 8;
    for (i + 4 <= r && (o ^= BigInt(n.getUint32(i, true)) * Me & j, o = Se(o, /* @__PURE__ */ BigInt("23")) * at + Rr & j, i += 4); i < r; ) o ^= BigInt(n.getUint8(i)) * Nr & j, o = Se(o, /* @__PURE__ */ BigInt("11")) * Me & j, i += 1;
    return o ^= o >> /* @__PURE__ */ BigInt("33"), o = o * at & j, o ^= o >> /* @__PURE__ */ BigInt("29"), o = o * Rr & j, o ^= o >> /* @__PURE__ */ BigInt("32"), o;
  }
  var us = new TextEncoder(), ds = new Uint32Array([1203114875, 1150766481, 2284105051, 2729912477, 1884591559, 770785867, 2667333959, 1550580529]);
  function ps(e, t) {
    return Number((e >> /* @__PURE__ */ BigInt("32")) * BigInt(t) >> /* @__PURE__ */ BigInt("32"));
  }
  function As(e) {
    let t = new Uint32Array(8), n = Number(e & /* @__PURE__ */ BigInt("0xffffffff")) | 0;
    for (let r = 0; r < 8; r++) t[r] = 1 << (Math.imul(n, ds[r]) >>> 27);
    return t;
  }
  function bn(e, t) {
    let n = ps(t, e.length >> 3) << 3, r = As(t);
    for (let i = 0; i < 8; i++) if ((e[n + i] & r[i]) === 0) return false;
    return true;
  }
  function Pr(e) {
    var _a3, _b, _c;
    let t = de(e), n = t.field_1;
    if (typeof n != "number" || n <= 0 || n % 32 !== 0 || !((_a3 = t.field_2) == null ? void 0 : _a3.field_1) || !((_b = t.field_3) == null ? void 0 : _b.field_1) || !((_c = t.field_4) == null ? void 0 : _c.field_1)) return;
    let { view: r, offset: i } = e;
    if (i + n > r.byteLength) throw new Error(`parquet bloom filter truncated: need ${n} bytes, have ${r.byteLength - i}`);
    let o = new Uint32Array(n >> 2);
    for (let s = 0; s < o.length; s++) o[s] = r.getUint32(i + s * 4, true);
    return e.offset = i + n, { numBytes: n, blocks: o };
  }
  function ct(e, t) {
    if (e == null) return;
    let { type: n, converted_type: r, logical_type: i } = t;
    if (n === "BOOLEAN") return typeof e != "boolean" ? void 0 : we(new Uint8Array([e ? 1 : 0]));
    if (n === "FLOAT") {
      if (typeof e != "number") return;
      let o = new ArrayBuffer(4);
      return new DataView(o).setFloat32(0, e, true), we(new Uint8Array(o));
    }
    if (n === "DOUBLE") {
      if (typeof e != "number") return;
      let o = new ArrayBuffer(8);
      return new DataView(o).setFloat64(0, e, true), we(new Uint8Array(o));
    }
    if (n === "INT32") {
      if (r === "DATE" || r === "DECIMAL" || r === "TIME_MILLIS" || (i == null ? void 0 : i.type) === "DATE" || (i == null ? void 0 : i.type) === "TIME" || (i == null ? void 0 : i.type) === "DECIMAL" || typeof e != "number" || !Number.isInteger(e)) return;
      let o = new ArrayBuffer(4);
      return new DataView(o).setInt32(0, e | 0, true), we(new Uint8Array(o));
    }
    if (n === "INT64") {
      if (r === "TIMESTAMP_MILLIS" || r === "TIMESTAMP_MICROS" || r === "TIME_MICROS" || r === "DECIMAL" || (i == null ? void 0 : i.type) === "TIMESTAMP" || (i == null ? void 0 : i.type) === "TIME" || (i == null ? void 0 : i.type) === "DECIMAL") return;
      let o;
      if (typeof e == "bigint") o = e;
      else if (typeof e == "number" && Number.isSafeInteger(e)) o = BigInt(e);
      else return;
      let s = new ArrayBuffer(8);
      return new DataView(s).setBigUint64(0, BigInt.asUintN(64, o), true), we(new Uint8Array(s));
    }
    if (n === "BYTE_ARRAY") return r === "JSON" || r === "BSON" || r === "DECIMAL" || (i == null ? void 0 : i.type) === "JSON" || (i == null ? void 0 : i.type) === "BSON" || (i == null ? void 0 : i.type) === "VARIANT" || (i == null ? void 0 : i.type) === "GEOMETRY" || (i == null ? void 0 : i.type) === "GEOGRAPHY" ? void 0 : typeof e == "string" ? we(us.encode(e)) : e instanceof Uint8Array ? we(e) : void 0;
    if (n === "FIXED_LEN_BYTE_ARRAY") return r === "DECIMAL" || r === "INTERVAL" || (i == null ? void 0 : i.type) === "DECIMAL" || (i == null ? void 0 : i.type) === "UUID" || (i == null ? void 0 : i.type) === "FLOAT16" || (i == null ? void 0 : i.type) === "GEOMETRY" || (i == null ? void 0 : i.type) === "GEOGRAPHY" ? void 0 : e instanceof Uint8Array ? we(e) : void 0;
  }
  function Fr(e) {
    let t = /* @__PURE__ */ new Set();
    return xn(e, t), t;
  }
  function xn(e, t) {
    if (e) {
      if ("$and" in e && Array.isArray(e.$and)) {
        for (let n of e.$and) xn(n, t);
        return;
      }
      if ("$or" in e && Array.isArray(e.$or)) {
        for (let n of e.$or) xn(n, t);
        return;
      }
      if (!("$nor" in e)) for (let [n, r] of Object.entries(e)) n.startsWith("$") || (typeof r == "object" && r !== null && !Array.isArray(r) ? ("$eq" in r || "$in" in r) && t.add(n) : t.add(n));
    }
  }
  function lt(e) {
    if (e === void 0) return null;
    if (typeof e == "bigint") return Number(e);
    if (Object.is(e, -0)) return 0;
    if (Array.isArray(e)) return e.map(lt);
    if (e instanceof Uint8Array) return Array.from(e);
    if (e instanceof Date) return e.toISOString();
    if (e instanceof Object) {
      let t = {};
      for (let n of Object.keys(e)) e[n] !== void 0 && (t[n] = lt(e[n]));
      return t;
    }
    return e;
  }
  function Ln(e, t) {
    for (let r = 0; r < t.length; r += 1e4) e.push(...t.slice(r, r + 1e4));
  }
  function se(e, t, n = true) {
    if (n ? e === t : e == t) return true;
    if (!e || !t || typeof e != "object" || typeof t != "object") return false;
    if (e instanceof Uint8Array && t instanceof Uint8Array) {
      if (e.length !== t.length) return false;
      for (let i = 0; i < e.length; i++) if (e[i] !== t[i]) return false;
      return true;
    }
    if (e instanceof Date || t instanceof Date) return e instanceof Date && t instanceof Date && e.getTime() === t.getTime();
    if (Array.isArray(e) && Array.isArray(t)) {
      if (e.length !== t.length) return false;
      for (let i = 0; i < e.length; i++) if (!se(e[i], t[i], n)) return false;
      return true;
    }
    let r = Object.keys(e);
    if (r.length !== Object.keys(t).length) return false;
    for (let i of r) if (!se(e[i], t[i], n)) return false;
    return true;
  }
  function Tn(e) {
    if (!e) return [];
    if (e.length === 1) return e[0];
    let t = [];
    for (let n of e) Ln(t, n);
    return t;
  }
  var Mr = new TextEncoder();
  function ze(e) {
    if (!e) return [];
    let t = [];
    return "$and" in e && Array.isArray(e.$and) ? t.push(...e.$and.flatMap(ze)) : "$or" in e && Array.isArray(e.$or) ? t.push(...e.$or.flatMap(ze)) : "$nor" in e && Array.isArray(e.$nor) ? t.push(...e.$nor.flatMap(ze)) : t.push(...Object.keys(e)), [...new Set(t)];
  }
  function vt(e) {
    return [...new Set(ze(e).map((t) => t.split(".")[0]))];
  }
  function _e(e, t, n = true) {
    return "$and" in t && Array.isArray(t.$and) ? t.$and.every((r) => _e(e, r, n)) : "$or" in t && Array.isArray(t.$or) ? t.$or.some((r) => _e(e, r, n)) : "$nor" in t && Array.isArray(t.$nor) ? !t.$nor.some((r) => _e(e, r, n)) : Object.entries(t).every(([r, i]) => {
      let o = ms(e, r);
      return typeof i != "object" || i === null || Array.isArray(i) ? se(o, i, n) : Object.entries(i || {}).every(([s, f]) => s === "$gt" ? o != null && o > f : s === "$gte" ? o != null && o >= f : s === "$lt" ? o != null && o < f : s === "$lte" ? o != null && o <= f : s === "$eq" ? se(o, f, n) : s === "$ne" ? !se(o, f, n) : s === "$in" ? Array.isArray(f) && Dr(o, f, n) : s === "$nin" ? Array.isArray(f) && !Dr(o, f, n) : s === "$not" ? !_e({ value: o }, { value: f }, n) : true);
    });
  }
  function Dr(e, t, n) {
    return t.some((r) => se(e, r, n) || Array.isArray(e) && e.some((i) => se(i, r, n)));
  }
  function He({ rowGroup: e, physicalColumns: t, filter: n, strict: r = true, bloomFilters: i, schemaElements: o }) {
    var _a3;
    if (!n) return false;
    if ("$and" in n && Array.isArray(n.$and)) return n.$and.some((s) => He({ rowGroup: e, physicalColumns: t, filter: s, strict: r, bloomFilters: i, schemaElements: o }));
    if ("$or" in n && Array.isArray(n.$or)) return n.$or.every((s) => He({ rowGroup: e, physicalColumns: t, filter: s, strict: r, bloomFilters: i, schemaElements: o }));
    if ("$nor" in n && Array.isArray(n.$nor)) return false;
    for (let [s, f] of Object.entries(n)) {
      let c = t.indexOf(s);
      if (c === -1) continue;
      let a = (_a3 = e.columns[c].meta_data) == null ? void 0 : _a3.statistics, { min: u, max: l, min_value: d, max_value: A, null_count: p } = a || {}, m = d !== void 0 ? d : u, h = A !== void 0 ? A : l, y = m !== void 0 && h !== void 0, g = i == null ? void 0 : i[s], I = o == null ? void 0 : o[s], x = _e({ value: null }, { value: f }, r) && (p === void 0 || p > 0);
      if (y && !x && kr(f, m, h, r, I)) return true;
      for (let [B, w] of Object.entries(f || {})) if (g && I && (B === "$eq" && vr(g, I, w) || B === "$in" && Array.isArray(w) && w.length > 0 && w.every((b) => vr(g, I, b)))) return true;
    }
    return false;
  }
  function vr(e, t, n) {
    let r = ct(n, t);
    if (r === void 0 || bn(e.blocks, r)) return false;
    if (n === 0 && (t.type === "FLOAT" || t.type === "DOUBLE")) {
      let i = ct(Object.is(n, -0) ? 0 : -0, t);
      return i !== void 0 && !bn(e.blocks, i);
    }
    return true;
  }
  function kr(e, t, n, r, i) {
    var _a3;
    if (t === void 0 || n === void 0) return false;
    let o = (i == null ? void 0 : i.type) === "FLOAT" || (i == null ? void 0 : i.type) === "DOUBLE" || ((_a3 = i == null ? void 0 : i.logical_type) == null ? void 0 : _a3.type) === "FLOAT16";
    for (let [s, f] of Object.entries(e || {})) {
      let c = We(t, f, r, i), a = We(n, f, r, i), l = !(t instanceof Uint8Array || n instanceof Uint8Array) && ((i == null ? void 0 : i.type) !== "BYTE_ARRAY" || typeof f == "string" && [...f].every((d) => d.charCodeAt(0) <= 127));
      if (s === "$gt" && l && a !== void 0 && a <= 0 || s === "$gte" && l && a !== void 0 && a < 0 || s === "$lt" && l && c !== void 0 && c >= 0 || s === "$lte" && l && c !== void 0 && c > 0) return true;
      if (s === "$eq") {
        let d = We(f, t, r, i), A = We(f, n, r, i);
        if (d !== void 0 && d < 0 || A !== void 0 && A > 0) return true;
      }
      if (s === "$ne" && !o && se(t, n, r) && se(t, f, r) || s === "$in" && Array.isArray(f) && f.every((d) => {
        let A = We(d, t, r, i), p = We(d, n, r, i);
        return A !== void 0 && A < 0 || p !== void 0 && p > 0;
      }) || s === "$nin" && !o && Array.isArray(f) && se(t, n, r) && f.some((d) => se(t, d, r))) return true;
    }
    return false;
  }
  function We(e, t, n, r) {
    if ((r == null ? void 0 : r.type) === "BYTE_ARRAY") return typeof e != "string" || typeof t != "string" ? void 0 : Yr(Mr.encode(e), Mr.encode(t));
    if (e instanceof Uint8Array || t instanceof Uint8Array) return !(e instanceof Uint8Array) || !(t instanceof Uint8Array) ? void 0 : Yr(e, t);
    if (e < t) return -1;
    if (e > t) return 1;
    if (se(e, t, n)) return 0;
  }
  function Yr(e, t) {
    let n = Math.min(e.length, t.length);
    for (let r = 0; r < n; r++) {
      if (e[r] < t[r]) return -1;
      if (e[r] > t[r]) return 1;
    }
    return e.length < t.length ? -1 : e.length > t.length ? 1 : 0;
  }
  function hs(e, t) {
    return _e({ value: null }, { value: e }, t);
  }
  function Dt(e, t, n, r = true) {
    var _a3;
    if (!e) return;
    if ("$and" in e && Array.isArray(e.$and)) {
      let o;
      for (let s of e.$and) o = Qr(o, Dt(s, t, n, r));
      return o;
    }
    if ("$or" in e && Array.isArray(e.$or)) {
      let o = [];
      for (let s of e.$or) {
        let f = Dt(s, t, n, r);
        if (!f) return;
        o = gs(o, f);
      }
      return o;
    }
    if ("$nor" in e && Array.isArray(e.$nor)) return;
    let i;
    for (let [o, s] of Object.entries(e)) {
      let f = t[o];
      if (!f) continue;
      let c = hs(s, r), a = [];
      for (let u = 0; u < f.pageStarts.length; u++) {
        let l = f.pageStarts[u], d = u + 1 < f.pageStarts.length ? f.pageStarts[u + 1] : n, A = (_a3 = f.nullCounts) == null ? void 0 : _a3[u], p = c && (A === void 0 || A > 0);
        if (!(!f.nullPages[u] && !p && kr(s, f.minValues[u], f.maxValues[u], r, f.element))) {
          let h = a[a.length - 1];
          h && h[1] === l ? h[1] = d : a.push([l, d]);
        }
      }
      i = Qr(i, a);
    }
    return i;
  }
  function Qr(e, t) {
    if (!e) return t;
    if (!t) return e;
    let n = [], r = 0, i = 0;
    for (; r < e.length && i < t.length; ) {
      let o = Math.max(e[r][0], t[i][0]), s = Math.min(e[r][1], t[i][1]);
      o < s && n.push([o, s]), e[r][1] < t[i][1] ? r++ : i++;
    }
    return n;
  }
  function gs(e, t) {
    let n = [], r = 0, i = 0;
    for (; r < e.length || i < t.length; ) {
      let o = i >= t.length || r < e.length && e[r][0] <= t[i][0] ? e[r++] : t[i++], s = n[n.length - 1];
      s && o[0] <= s[1] ? s[1] = Math.max(s[1], o[1]) : n.push([o[0], o[1]]);
    }
    return n;
  }
  function ms(e, t) {
    let n = e;
    for (let r of t.split(".")) n = n == null ? void 0 : n[r];
    return n;
  }
  var Ze = 1 << 21, ys = 8192;
  function Vr(e) {
    let { metadata: t, rowStart: n = 0, columns: r, useOffsetIndex: i = false } = e;
    if (!t) throw new Error("parquetPlan requires metadata");
    let o = [], s = [], f = [], c = oe(t), a = Gr(e);
    for (let u of a.groups) {
      let l = Wr({ ...u, schemaTree: c, columns: r, useOffsetIndex: i });
      o.push(...l.groups), s.push(...l.fetches), f.push(...l.indexes);
    }
    return s.push(...Ke(f, 0, Ze)), { metadata: t, rowStart: n, rowEnd: a.rowEnd, columns: r, fetches: s, groups: o };
  }
  function Gr({ metadata: e, rowStart: t = 0, rowEnd: n = 1 / 0, columns: r, filter: i, filterStrict: o = true, bloomFiltersByGroup: s, schemaElements: f, pageRangesByGroup: c, pageLocationsByGroup: a }) {
    if (!e) throw new Error("parquetPlan requires metadata");
    let u = oe(e), l = Pt(u), d = i ? { ...Zr(u), ...f } : f, A = [], p = 0;
    for (let m = 0; m < e.row_groups.length; m++) {
      let h = e.row_groups[m], y = Number(h.num_rows), g = p + y;
      if (y > 0 && g > t && p < n && !He({ rowGroup: h, physicalColumns: l, filter: i, strict: o, bloomFilters: s == null ? void 0 : s[m], schemaElements: d })) {
        let I = Math.max(t - p, 0), x = Math.min(n - p, y), B = c == null ? void 0 : c[m], w = a == null ? void 0 : a[m], b = B ? B.map(([L, C]) => [Math.max(L, I), Math.min(C, x)]).filter(([L, C]) => L < C) : [[I, x]];
        b.length > 1 && (b = h.columns.every((C) => {
          var _a3, _b;
          let R = (_a3 = C.meta_data) == null ? void 0 : _a3.path_in_schema[0], O = (_b = C.meta_data) == null ? void 0 : _b.path_in_schema.join(".");
          return r && R && !r.includes(R) ? true : !!(C.offset_index_offset && C.offset_index_length) || !!(O && (w == null ? void 0 : w[O]));
        }) ? ws(b, h, r, w) : [[b[0][0], b[b.length - 1][1]]]), b.length && A.push({ rowGroup: h, groupIndex: m, groupStart: p, groupRows: y, ranges: b, pageRanges: B, pageLocations: w });
      }
      p = g;
    }
    return { groups: A, rowEnd: isFinite(n) ? n : p };
  }
  function Wr({ rowGroup: e, schemaTree: t, groupStart: n, groupRows: r, ranges: i, columns: o, useOffsetIndex: s = false, pageRanges: f, pageLocations: c }) {
    let a = [], u = [], l = [], d = i.length > 1 || i[0][0] > 0 || i[0][1] < r;
    for (let h of e.columns) {
      let y = h.meta_data;
      if (h.file_path) throw new Error("parquet file_path not supported");
      if (!y) throw new Error("parquet column metadata is undefined");
      if (o && !o.includes(y.path_in_schema[0])) continue;
      let g = In(t, y.path_in_schema), I = y.dictionary_page_offset || y.data_page_offset, x = Number(I), B = Number(I + y.total_compressed_size), w = c == null ? void 0 : c[y.path_in_schema.join(".")];
      if (w && d) a.push({ columnMetadata: y, schemaPath: g, pageLocations: w, range: { startByte: x, endByte: B } });
      else if ((s || f) && h.offset_index_offset && h.offset_index_length && d) {
        let b = Number(h.offset_index_offset);
        a.push({ columnMetadata: y, schemaPath: g, offsetIndex: { startByte: b, endByte: b + h.offset_index_length }, range: { startByte: Number(I), endByte: B } });
      } else a.push({ columnMetadata: y, schemaPath: g, range: { startByte: x, endByte: B } });
    }
    let A = [], p;
    for (let h of a) "pageLocations" in h || ("offsetIndex" in h ? l.push(h.offsetIndex) : o ? A.push(h.range) : p && h.range.endByte - p.startByte <= Ze ? p.endByte = h.range.endByte : (p && u.push(p), p = { ...h.range }));
    return p && u.push(p), u.push(...Ke(A, ys, Ze)), { groups: i.map(([h, y]) => ({ chunks: a, rowGroup: e, groupStart: n, groupRows: r, selectStart: h, selectEnd: y })), fetches: u, indexes: l };
  }
  function ws(e, t, n, r) {
    let i = t.columns.filter((s) => {
      var _a3;
      return !n || n.includes(((_a3 = s.meta_data) == null ? void 0 : _a3.path_in_schema[0]) || "");
    }).map((s) => {
      var _a3;
      return r == null ? void 0 : r[((_a3 = s.meta_data) == null ? void 0 : _a3.path_in_schema.join(".")) || ""];
    }), o = [];
    for (let s of e) {
      let f = o[o.length - 1], c = f && i.some((a) => {
        if (!a) return true;
        let u = qr(f, a, Number(t.num_rows)), l = qr(s, a, Number(t.num_rows));
        return u[0] <= l[1] && l[0] <= u[1];
      });
      f && c ? f[1] = s[1] : o.push([...s]);
    }
    return o;
  }
  function qr([e, t], n, r) {
    let i = 1 / 0, o = -1 / 0;
    for (let s = 0; s < n.length; s++) {
      let f = Number(n[s].first_row_index);
      (s + 1 < n.length ? Number(n[s + 1].first_row_index) : r) > e && f < t && (i = Math.min(i, s), o = s);
    }
    return [i, o];
  }
  async function zr({ file: e, metadata: t, filter: n, filterStrict: r = true, rowStart: i = 0, rowEnd: o = 1 / 0 }) {
    let s = t.row_groups.map(() => ({})), f = Fr(n);
    if (f.size === 0) return s;
    let c = Pt(oe(t)), a = [], u = 0;
    if (t.row_groups.forEach((l, d) => {
      var _a3;
      let A = Number(l.num_rows), p = u + A, m = A > 0 && p > i && u < o;
      if (u = p, !!m && !He({ rowGroup: l, physicalColumns: c, filter: n, strict: r })) for (let h of f) {
        let y = c.indexOf(h);
        if (y === -1) continue;
        let g = (_a3 = l.columns[y]) == null ? void 0 : _a3.meta_data;
        if (!(g == null ? void 0 : g.bloom_filter_offset) || !g.bloom_filter_length) continue;
        let I = Number(g.bloom_filter_offset), x = I + g.bloom_filter_length;
        a.push({ rgIdx: d, colName: h, startByte: I, endByte: x });
      }
    }), a.length) {
      let l = je(e, { fetches: Ke(a, 0, Ze) });
      await Promise.all(a.map(async ({ rgIdx: d, colName: A, startByte: p, endByte: m }) => {
        let h = await l.slice(p, m), y = Pr({ view: new DataView(h), offset: 0 });
        y && (s[d][A] = y);
      }));
    }
    return s;
  }
  async function Hr({ file: e, metadata: t, filter: n, filterStrict: r = true, rowStart: i = 0, rowEnd: o = 1 / 0, columns: s, bloomFiltersByGroup: f, schemaElements: c, parsers: a }) {
    let u = t.row_groups.map(() => {
    }), l = t.row_groups.map(() => ({}));
    if (n && "$nor" in n && Array.isArray(n.$nor)) return { pageRangesByGroup: u, pageLocationsByGroup: l };
    let d = ze(n);
    if (!d.length) return { pageRangesByGroup: u, pageLocationsByGroup: l };
    let A = oe(t), p = Pt(A), m = { ...Zr(A), ...c }, h = [], y = [], g = [], I = 0;
    if (t.row_groups.forEach((x, B) => {
      let w = Number(x.num_rows), b = I + w, L = w > 0 && b > i && I < o;
      if (I = b, !L || He({ rowGroup: x, physicalColumns: p, filter: n, strict: r, bloomFilters: f == null ? void 0 : f[B], schemaElements: m })) return;
      let C = {}, R = 0, O = /* @__PURE__ */ new Set(), P = false;
      for (let S of d) {
        let _ = p.indexOf(S);
        if (_ === -1) continue;
        let U = x.columns[_];
        if (!(U == null ? void 0 : U.meta_data) || !U.column_index_offset || !U.column_index_length || !U.offset_index_offset || !U.offset_index_length) continue;
        let Y = m[S];
        if (!Y) continue;
        P = true, O.add(S);
        let H = Number(U.column_index_offset), D = Number(U.offset_index_offset), k = H + U.column_index_length, fe = D + U.offset_index_length;
        h.push({ startByte: H, endByte: k }, { startByte: D, endByte: fe }), R++, y.push(async (te) => {
          let [le, N] = await Promise.all([te.slice(H, k), te.slice(D, fe)]), J = _r({ view: new DataView(le), offset: 0 }, Y, a), ee = ft({ view: new DataView(N), offset: 0 });
          l[B][S] = ee.page_locations, C[S] = { minValues: J.min_values, maxValues: J.max_values, nullPages: J.null_pages, nullCounts: J.null_counts, pageStarts: ee.page_locations.map((X) => Number(X.first_row_index)), element: Y };
        });
      }
      if (P) for (let S of x.columns) {
        let _ = S.meta_data;
        if (!_) continue;
        let U = _.path_in_schema[0], F = _.path_in_schema.join(".");
        if (s && !s.includes(U) || O.has(F) || !S.offset_index_offset || !S.offset_index_length) continue;
        O.add(F);
        let Y = Number(S.offset_index_offset), H = Y + S.offset_index_length;
        h.push({ startByte: Y, endByte: H }), R++, y.push(async (D) => {
          let k = await D.slice(Y, H), fe = ft({ view: new DataView(k), offset: 0 });
          l[B][F] = fe.page_locations;
        });
      }
      R && g.push({ rgIdx: B, groupRows: w, columnPages: C });
    }), y.length) {
      let x = je(e, { fetches: Ke(h) });
      await Promise.all(y.map((B) => B(x)));
      for (let { rgIdx: B, groupRows: w, columnPages: b } of g) u[B] = Dt(n, b, w, r);
    }
    return { pageRangesByGroup: u, pageLocationsByGroup: l };
  }
  function Ke(e, t = 0, n = 1 / 0) {
    let r = e.map((o) => ({ ...o })).sort((o, s) => o.startByte - s.startByte || o.endByte - s.endByte), i = [];
    for (let o of r) {
      let s = i[i.length - 1];
      s && o.startByte <= s.endByte + t && Math.max(s.endByte, o.endByte) - s.startByte <= n ? s.endByte = Math.max(s.endByte, o.endByte) : i.push(o);
    }
    return i;
  }
  function Zr(e) {
    let t = {};
    function n(r) {
      if (r.children.length) for (let i of r.children) n(i);
      else t[r.path.join(".")] = r.element;
    }
    return n(e), t;
  }
  function je(e, { fetches: t }) {
    let n = t.map(({ startByte: r, endByte: i }) => {
      try {
        return e.slice(r, i);
      } catch (o) {
        return Promise.reject(o);
      }
    });
    return { byteLength: e.byteLength, slice(r, i = e.byteLength) {
      let o = t.findIndex(({ startByte: s, endByte: f }) => s <= r && i <= f);
      if (o < 0) return e.slice(r, i);
      if (t[o].startByte !== r || t[o].endByte !== i) {
        let s = r - t[o].startByte, f = i - t[o].startByte;
        return n[o] instanceof Promise ? n[o].then((c) => c.slice(s, f)) : n[o].slice(s, f);
      } else return n[o];
    } };
  }
  var Cn = new TextDecoder("utf-8", { ignoreBOM: true }), Kr = /* @__PURE__ */ new WeakMap();
  function Sn(e, t = ye) {
    if (Array.isArray(e)) return e.map((n) => Sn(n, t));
    if (typeof e != "object") return e;
    if ("metadata" in e) {
      let n = Is(e.metadata), r = e.typed_value && Yt(e.typed_value, n, t), i = e.value && ut(Qt(e.value), n, t);
      return r && i ? { ...i, ...r } : r != null ? r : i;
    }
    return e;
  }
  function Yt(e, t, n) {
    if (e instanceof Date) return e;
    if (e && typeof e == "object" && !Array.isArray(e) && !(e instanceof Uint8Array)) {
      if ("typed_value" in e && e.typed_value !== null && e.typed_value !== void 0) return Yt(e.typed_value, t, n);
      if ("value" in e && e.value instanceof Uint8Array) return ut(Qt(e.value), t, n);
      if ("typed_value" in e || "value" in e) return null;
      let r = {};
      for (let [i, o] of Object.entries(e)) t.dictionary.includes(i) && (r[i] = Yt(o, t, n));
      return r;
    }
    return e instanceof Uint8Array ? ut(Qt(e), t, n) : Array.isArray(e) ? e.map((r) => Yt(r, t, n)) : e;
  }
  function Qt(e) {
    return { view: new DataView(e.buffer, e.byteOffset, e.byteLength), offset: 0 };
  }
  function Is(e) {
    let t = Kr.get(e);
    if (t) return t;
    let n = Qt(e), r = n.view.getUint8(n.offset++), i = r & 15;
    if (i !== 1) throw new Error(`parquet unsupported variant metadata version: ${i}`);
    let o = (r >> 4 & 1) === 1, s = (r >> 6 & 3) + 1, f = De(n, s), c = new Array(f + 1);
    for (let d = 0; d < c.length; d++) c[d] = De(n, s);
    let a = n.offset, u = new Array(f);
    for (let d = 0; d < f; d++) {
      let A = c[d], p = c[d + 1], m = new Uint8Array(e.buffer, e.byteOffset + a + A, p - A);
      u[d] = Cn.decode(m);
    }
    let l = { dictionary: u, sorted: o };
    return Kr.set(e, l), l;
  }
  function De(e, t) {
    let n = 0;
    for (let r = 0; r < t; r++) n |= e.view.getUint8(e.offset + r) << r * 8;
    return e.offset += t, n;
  }
  function ut(e, t, n) {
    let r = e.view.getUint8(e.offset++), i = r & 3, o = r >> 2;
    if (i === 0) return Es(e, o, n);
    if (i === 2) return Bs(e, o, t, n);
    if (i === 3) return xs(e, o, t, n);
    let s = new Uint8Array(e.view.buffer, e.view.byteOffset + e.offset, o);
    return e.offset += o, Cn.decode(s);
  }
  function Es(e, t, n) {
    switch (t) {
      case 0:
        return null;
      case 1:
        return true;
      case 2:
        return false;
      case 3: {
        let r = e.view.getInt8(e.offset);
        return e.offset += 1, r;
      }
      case 4: {
        let r = e.view.getInt16(e.offset, true);
        return e.offset += 2, r;
      }
      case 5: {
        let r = e.view.getInt32(e.offset, true);
        return e.offset += 4, r;
      }
      case 6: {
        let r = e.view.getBigInt64(e.offset, true);
        return e.offset += 8, r;
      }
      case 7: {
        let r = e.view.getFloat64(e.offset, true);
        return e.offset += 8, r;
      }
      case 8:
        return Un(e, 4);
      case 9:
        return Un(e, 8);
      case 10:
        return Un(e, 16);
      case 11: {
        let r = e.view.getInt32(e.offset, true);
        return e.offset += 4, n.dateFromDays(r);
      }
      case 12:
      case 13: {
        let r = e.view.getBigInt64(e.offset, true);
        return e.offset += 8, n.timestampFromMicroseconds(r);
      }
      case 14: {
        let r = e.view.getFloat32(e.offset, true);
        return e.offset += 4, r;
      }
      case 15:
        return jr(e);
      case 16: {
        let r = jr(e);
        return Cn.decode(r);
      }
      case 17: {
        let r = e.view.getBigInt64(e.offset, true);
        return e.offset += 8, r;
      }
      case 18:
      case 19: {
        let r = e.view.getBigInt64(e.offset, true);
        return e.offset += 8, n.timestampFromNanoseconds(r);
      }
      case 20: {
        let r = new Uint8Array(e.view.buffer, e.view.byteOffset + e.offset, 16);
        e.offset += 16;
        let i = Array.from(r, (o) => o.toString(16).padStart(2, "0")).join("");
        return `${i.slice(0, 8)}-${i.slice(8, 12)}-${i.slice(12, 16)}-${i.slice(16, 20)}-${i.slice(20)}`;
      }
      default:
        throw new Error(`parquet unsupported variant primitive type: ${t}`);
    }
  }
  function Bs(e, t, n, r) {
    let i = (t & 3) + 1, o = (t >> 2 & 3) + 1, f = t >> 4 & 1 ? De(e, 4) : e.view.getUint8(e.offset++), c = new Array(f);
    for (let l = 0; l < f; l++) c[l] = De(e, o);
    let a = new Array(f + 1);
    for (let l = 0; l < a.length; l++) a[l] = De(e, i);
    let u = {};
    for (let l = 0; l < f; l++) {
      let d = n.dictionary[c[l]], A = { view: e.view, offset: e.offset + a[l] };
      u[d] = ut(A, n, r);
    }
    return e.offset += a[a.length - 1], u;
  }
  function xs(e, t, n, r) {
    let i = t & 3, o = t >> 2 & 1, s = i + 1, f = De(e, o ? 4 : 1), c = new Array(f + 1);
    for (let l = 0; l < c.length; l++) c[l] = De(e, s);
    let a = e.offset, u = new Array(f);
    for (let l = 0; l < f; l++) {
      let d = { view: e.view, offset: a + c[l] };
      u[l] = ut(d, n, r);
    }
    return e.offset = a + c[c.length - 1], u;
  }
  function Un(e, t) {
    let n = e.view.getUint8(e.offset);
    e.offset += 1;
    let r;
    if (t === 4) r = BigInt(e.view.getInt32(e.offset, true)), e.offset += 4;
    else if (t === 8) r = e.view.getBigInt64(e.offset, true), e.offset += 8;
    else {
      let i = e.view.getBigUint64(e.offset, true);
      r = e.view.getBigInt64(e.offset + 8, true) << /* @__PURE__ */ BigInt("64") | i, e.offset += 16;
    }
    return Number(r) / 10 ** n;
  }
  function jr(e) {
    let t = e.view.getUint32(e.offset, true);
    e.offset += 4;
    let n = new Uint8Array(e.view.buffer, e.view.byteOffset + e.offset, t);
    return e.offset += t, n;
  }
  function kt(e, t, n, r, i, o) {
    let s = [], f = Je(e, 0, 0, { columns: t, parsers: n, leaves: s, schemaPath: o });
    for (let a of s) Ls(a, r - a.skipped);
    let c = new Array(Math.max(i - r, 0));
    for (let a = 0; a < c.length; a++) c[a] = f();
    return c;
  }
  function Je(e, t, n, r, i) {
    let { repetition_type: o } = e.element;
    o !== "REQUIRED" && t++, o === "REPEATED" && n++;
    let s = r.leaves.length, f = bs(e, t, n, r, i), c = r.leaves.slice(s), [a] = c;
    if (o === "REPEATED") return () => {
      if (a.definitionLevels[a.i] < t) return _n(c, []);
      let { repetitionLevels: u } = a, l = 1;
      for (let A = a.i + 1; u[A] >= n; A++) u[A] === n && l++;
      let d = new Array(l);
      for (let A = 0; A < l; A++) d[A] = f();
      return d;
    };
    if (o === "OPTIONAL") {
      if (!e.children.length) {
        let { definitionLevels: u } = a;
        return () => u[a.i++] === t ? Jr(a) : null;
      }
      return () => a.definitionLevels[a.i] < t ? _n(c, null) : f();
    }
    return f;
  }
  function bs(e, t, n, r, i) {
    var _a3, _b;
    let { children: o } = e;
    if (!o.length) {
      let a = r.columns.get(e.path.join("."));
      if (!(a == null ? void 0 : a.definitionLevels) || !a.repetitionLevels) throw new Error(`parquet column missing levels: ${e.path.join(".")}`);
      let { skipped: u, data: l, definitionLevels: d, repetitionLevels: A } = a, p = { skipped: u, definitionLevels: d, repetitionLevels: A, data: l, values: (_a3 = l[0]) != null ? _a3 : [], maxDefinitionLevel: t, i: 0, v: 0, page: 0 };
      return r.leaves.push(p), () => (p.i++, Jr(p));
    }
    if (r.schemaPath) return Je(r.schemaPath[e.path.length + 1], t, n, r);
    if (i && o.length === 1) return Je(o[0], t, n, r);
    if (it(e)) return Je(o[0], t, n, r, true);
    if (Ve(e)) {
      let a = r.leaves.length;
      t++, n++;
      let [u, l] = o[0].children.map((p) => Je(p, t, n, r)), d = r.leaves.slice(a), [A] = d;
      return () => {
        let p = {};
        if (A.definitionLevels[A.i] < t) return _n(d, p);
        do {
          let m = u();
          p[m] = l();
        } while (A.repetitionLevels[A.i] === n);
        return p;
      };
    }
    let s = o.map((a) => a.element.name), f = o.map((a) => Je(a, t, n, r)), c = ((_b = e.element.logical_type) == null ? void 0 : _b.type) === "VARIANT";
    return () => {
      let a = {};
      for (let u = 0; u < f.length; u++) a[s[u]] = f[u]();
      return c ? Sn(a, r.parsers) : a;
    };
  }
  function Jr(e) {
    for (; e.v >= e.values.length; ) e.v -= e.values.length, e.values = e.data[++e.page];
    return e.values[e.v++];
  }
  function _n(e, t) {
    for (let n = 0; n < e.length; n++) e[n].i++;
    return t;
  }
  function Ls(e, t) {
    let { definitionLevels: n, repetitionLevels: r, maxDefinitionLevel: i } = e, { i: o, v: s } = e;
    for (; t > 0; t--) do
      n[o] < i || s++, o++;
    while (r[o]);
    e.i = o, e.v = s;
  }
  var Xr = [1, 10, 100, 1e3, 1e4, 1e5, 1e6, 1e7, 1e8, 1e9, 1e10, 1e11, 1e12, 1e13, 1e14, 1e15, 1e16, 1e17, 1e18], $r = [1, 0.1, 0.01, 1e-3, 1e-4, 1e-5, 1e-6, 1e-7, 1e-8, 1e-9, 1e-10, 1e-11, 1e-12, 1e-13, 1e-14, 1e-15, 1e-16, 1e-17, 1e-18], Ts = Xr.slice(0, 11).map(Math.fround), Us = $r.slice(0, 11).map(Math.fround);
  function Rn(e, t, n) {
    if (n === "FLOAT") return Cs(e, t);
    if (n === "DOUBLE") return Ss(e, t);
    throw new Error(`ALP encoding unsupported type: ${n}`);
  }
  function ei(e) {
    let { view: t } = e, n = t.getUint8(e.offset++);
    if (n !== 0) throw new Error(`ALP unsupported compression mode: ${n}`);
    let r = t.getUint8(e.offset++);
    if (r !== 0) throw new Error(`ALP unsupported integer encoding: ${r}`);
    let i = t.getUint8(e.offset++);
    if (i < 3 || i > 15) throw new Error(`ALP invalid log_vector_size: ${i}`);
    let o = 1 << i, s = t.getInt32(e.offset, true);
    e.offset += 4;
    let f = Math.ceil(s / o), c = e.offset;
    return e.offset += f * 4, { vectorSize: o, numElements: s, numVectors: f, offsetArrayStart: c };
  }
  function Cs(e, t) {
    let { view: n } = e, { vectorSize: r, numElements: i, numVectors: o, offsetArrayStart: s } = ei(e);
    if (i !== t) throw new Error(`ALP num_elements ${i} does not match expected ${t}`);
    let f = new Float32Array(t), c = new Uint8Array(f.buffer);
    for (let a = 0; a < o; a++) {
      e.offset = s + n.getUint32(s + a * 4, true);
      let u = a * r, l = Math.min(r, i - u), d = n.getUint8(e.offset++), A = n.getUint8(e.offset++), p = n.getUint16(e.offset, true);
      e.offset += 2;
      let m = n.getInt32(e.offset, true);
      e.offset += 4;
      let h = n.getUint8(e.offset++), y = ni(e, l, h), g = Ts[A], I = Us[d];
      for (let x = 0; x < l; x++) {
        let B = y[x] + m | 0;
        f[u + x] = Math.fround(Math.fround(B) * g) * I;
      }
      ti(e, p, 4, c, u);
    }
    return f;
  }
  function Ss(e, t) {
    let { view: n } = e, { vectorSize: r, numElements: i, numVectors: o, offsetArrayStart: s } = ei(e);
    if (i !== t) throw new Error(`ALP num_elements ${i} does not match expected ${t}`);
    let f = new Float64Array(t), c = new Uint8Array(f.buffer);
    for (let a = 0; a < o; a++) {
      e.offset = s + n.getUint32(s + a * 4, true);
      let u = a * r, l = Math.min(r, i - u), d = n.getUint8(e.offset++), A = n.getUint8(e.offset++), p = n.getUint16(e.offset, true);
      e.offset += 2;
      let m = n.getBigInt64(e.offset, true);
      e.offset += 8;
      let h = n.getUint8(e.offset++), y = Xr[A], g = $r[d], I = Number(m);
      if (h <= 32 && Number.isSafeInteger(I)) {
        let x = ni(e, l, h);
        for (let B = 0; B < l; B++) f[u + B] = (x[B] + I) * y * g;
      } else {
        let x = _s(e, l, h);
        for (let B = 0; B < l; B++) {
          let w = BigInt.asIntN(64, x[B] + m);
          f[u + B] = Number(w) * y * g;
        }
      }
      ti(e, p, 8, c, u);
    }
    return f;
  }
  function ti(e, t, n, r, i) {
    if (!t) return;
    let { view: o } = e, s = e.offset, f = s + t * 2, c = new Uint8Array(o.buffer, o.byteOffset + f, t * n);
    for (let a = 0; a < t; a++) {
      let u = o.getUint16(s + a * 2, true), l = (i + u) * n;
      r.set(c.subarray(a * n, (a + 1) * n), l);
    }
    e.offset = f + t * n;
  }
  function ni(e, t, n) {
    let r = new Uint32Array(t);
    if (!n) return r;
    let { view: i } = e, o = e.offset, s = 2 ** n, f = 0;
    for (let c = 0; c < t; c++) {
      let a = o + (f >>> 3), u = f & 7, l = i.getUint8(a++) >>> u, d = 8 - u;
      for (; d < n; ) l += i.getUint8(a++) * 2 ** d, d += 8;
      r[c] = l % s, f += n;
    }
    return e.offset = o + Math.ceil(t * n / 8), r;
  }
  function _s(e, t, n) {
    let r = new BigUint64Array(t);
    if (!n) return r;
    let { view: i } = e, o = e.offset, s = (/* @__PURE__ */ BigInt("1") << BigInt(n)) - /* @__PURE__ */ BigInt("1"), f = /* @__PURE__ */ BigInt("0"), c = 0, a = o;
    for (let u = 0; u < t; u++) {
      for (; c < n; ) f |= BigInt(i.getUint8(a++)) << BigInt(c), c += 8;
      r[u] = f & s, f >>= BigInt(n), c -= n;
    }
    return e.offset = o + Math.ceil(t * n / 8), r;
  }
  function Xe(e, t, n) {
    if (n instanceof Int32Array) {
      Rs(e, t, n);
      return;
    }
    let r = ie(e), i = ie(e);
    ie(e);
    let o = Ft(e), s = 0;
    n[s++] = o;
    let f = r / i;
    for (; s < t; ) {
      let c = Ft(e), a = new Uint8Array(i);
      for (let u = 0; u < i; u++) a[u] = e.view.getUint8(e.offset++);
      for (let u = 0; u < i && s < t; u++) {
        let l = a[u];
        if (l) {
          let d = 0, A = f, p = (/* @__PURE__ */ BigInt("1") << BigInt(l)) - /* @__PURE__ */ BigInt("1");
          for (; A && s < t; ) {
            let m = BigInt(e.view.getUint32(e.offset, true) >>> d) & p;
            for (d += l; d >= 32; ) d -= 32, e.offset += 4, d && (m |= BigInt(e.view.getUint32(e.offset, true)) << BigInt(l - d) & p);
            let h = c + m;
            o += h, n[s++] = o, A--;
          }
          A && (e.offset += Math.ceil((A * l + d) / 8));
        } else for (let d = 0; d < f && s < t; d++) o += c, n[s++] = o;
      }
    }
  }
  function Rs(e, t, n) {
    let r = ie(e), i = ie(e);
    ie(e);
    let o = ri(e), s = 0;
    n[s++] = o;
    let f = r / i, { view: c } = e;
    for (; s < t; ) {
      let a = ri(e), u = e.offset, l = u + i;
      for (let d = 0; d < i && s < t; d++) {
        let A = c.getUint8(u + d), p = l + f * A / 8, m = 0;
        for (let h = 0; h < f && s < t; h++) {
          let y = 0, g = 0;
          for (; g < A; ) {
            let I = Math.min(8 - m, A - g);
            g < 32 && (y |= (c.getUint8(l) >>> m & (1 << I) - 1) << g), g += I, m += I, m === 8 && (m = 0, l++);
          }
          o = o + a + y | 0, n[s++] = o;
        }
        l = p;
      }
      e.offset = l;
    }
  }
  function ri(e) {
    let t = e.offset, n = ie(e), r = e.offset - t === 5 ? e.view.getUint8(t + 4) >>> 4 & 1 : 0;
    return (n >>> 1 | r << 31) ^ -(n & 1);
  }
  function Nn(e, t, n) {
    let r = new Int32Array(t);
    Xe(e, t, r);
    for (let i = 0; i < t; i++) n[i] = new Uint8Array(e.view.buffer, e.view.byteOffset + e.offset, r[i]), e.offset += r[i];
  }
  var ii = 32;
  function On(e, t, n) {
    let r = new Int32Array(t);
    Xe(e, t, r);
    let i = new Int32Array(t);
    Xe(e, t, i);
    let o = 0;
    for (let u = 0; u < t; u++) {
      let l = r[u];
      l && (o += l + i[u]);
    }
    let s = new Uint8Array(o), f = new Uint8Array(e.view.buffer, e.view.byteOffset, e.view.byteLength), c = 0, { offset: a } = e;
    for (let u = 0; u < t; u++) {
      let l = r[u], d = i[u];
      if (l) {
        let A = n[u - 1], p = s.subarray(c, c + l + d);
        if (l < ii) for (let m = 0; m < l; m++) p[m] = A[m];
        else p.set(A.subarray(0, l));
        if (d < ii) for (let m = 0; m < d; m++) p[l + m] = f[a + m];
        else p.set(f.subarray(a, a + d), l);
        n[u] = p, c += l + d;
      } else n[u] = f.subarray(a, a + d);
      a += d;
    }
    e.offset = a;
  }
  function Ie(e, t, n, r) {
    r === void 0 && (r = e.view.getUint32(e.offset, true), e.offset += 4);
    let i = e.offset, o = 0;
    for (; o < n.length; ) {
      let s = ie(e);
      if (s & 1) o = Os(e, s, t, n, o);
      else {
        let f = s >>> 1;
        Ns(e, f, t, n, o), o += f;
      }
    }
    e.offset = i + r;
  }
  function Ns(e, t, n, r, i) {
    let o = n + 7 >> 3, s = 0;
    for (let f = 0; f < o; f++) s |= e.view.getUint8(e.offset++) << (f << 3);
    for (let f = 0; f < t; f++) r[i + f] = s;
  }
  function Os(e, t, n, r, i) {
    let o = t >> 1 << 3, s = (1 << n) - 1, f = 0;
    if (e.offset < e.view.byteLength) f = e.view.getUint8(e.offset++);
    else if (s) throw new Error(`parquet bitpack offset ${e.offset} out of range`);
    let c = 8, a = 0;
    for (; o; ) a > 8 ? (a -= 8, c -= 8, f >>>= 8) : c - a < n ? (f |= e.view.getUint8(e.offset) << c, e.offset++, c += 8) : (i < r.length && (r[i++] = f >> a & s), o--, a += n);
    return i;
  }
  function Pn(e, t, n, r) {
    let i = Ps(n, r), o = new Uint8Array(t * i);
    for (let s = 0; s < i; s++) for (let f = 0; f < t; f++) o[f * i + s] = e.view.getUint8(e.offset++);
    if (n === "FLOAT") return new Float32Array(o.buffer);
    if (n === "DOUBLE") return new Float64Array(o.buffer);
    if (n === "INT32") return new Int32Array(o.buffer);
    if (n === "INT64") return new BigInt64Array(o.buffer);
    if (n === "FIXED_LEN_BYTE_ARRAY") {
      let s = new Array(t);
      for (let f = 0; f < t; f++) s[f] = o.subarray(f * i, (f + 1) * i);
      return s;
    }
    throw new Error(`parquet byte_stream_split unsupported type: ${n}`);
  }
  function Ps(e, t) {
    switch (e) {
      case "INT32":
      case "FLOAT":
        return 4;
      case "INT64":
      case "DOUBLE":
        return 8;
      case "FIXED_LEN_BYTE_ARRAY":
        if (!t) throw new Error("parquet byteWidth missing type_length");
        return t;
      default:
        throw new Error(`parquet unsupported type: ${e}`);
    }
  }
  function dt(e, t, n, r) {
    if (n === 0) return [];
    if (t === "BOOLEAN") return Fs(e, n);
    if (t === "INT32") return Ms(e, n);
    if (t === "INT64") return Ds(e, n);
    if (t === "INT96") return vs(e, n);
    if (t === "FLOAT") return Ys(e, n);
    if (t === "DOUBLE") return Qs(e, n);
    if (t === "BYTE_ARRAY") return ks(e, n);
    if (t === "FIXED_LEN_BYTE_ARRAY") {
      if (!r) throw new Error("parquet missing fixed length");
      return qs(e, n, r);
    } else throw new Error(`parquet unhandled type: ${t}`);
  }
  function Fs(e, t) {
    let n = new Array(t);
    for (let r = 0; r < t; r++) {
      let i = e.offset + (r / 8 | 0), o = r % 8, s = e.view.getUint8(i);
      n[r] = (s & 1 << o) !== 0;
    }
    return e.offset += Math.ceil(t / 8), n;
  }
  function Ms(e, t) {
    let n = (e.view.byteOffset + e.offset) % 4 ? new Int32Array(qt(e.view.buffer, e.view.byteOffset + e.offset, t * 4)) : new Int32Array(e.view.buffer, e.view.byteOffset + e.offset, t);
    return e.offset += t * 4, n;
  }
  function Ds(e, t) {
    let n = (e.view.byteOffset + e.offset) % 8 ? new BigInt64Array(qt(e.view.buffer, e.view.byteOffset + e.offset, t * 8)) : new BigInt64Array(e.view.buffer, e.view.byteOffset + e.offset, t);
    return e.offset += t * 8, n;
  }
  function vs(e, t) {
    let n = new Array(t);
    for (let r = 0; r < t; r++) {
      let i = e.view.getBigInt64(e.offset + r * 12, true), o = e.view.getInt32(e.offset + r * 12 + 8, true);
      n[r] = BigInt(o) << /* @__PURE__ */ BigInt("64") | i;
    }
    return e.offset += t * 12, n;
  }
  function Ys(e, t) {
    let n = (e.view.byteOffset + e.offset) % 4 ? new Float32Array(qt(e.view.buffer, e.view.byteOffset + e.offset, t * 4)) : new Float32Array(e.view.buffer, e.view.byteOffset + e.offset, t);
    return e.offset += t * 4, n;
  }
  function Qs(e, t) {
    let n = (e.view.byteOffset + e.offset) % 8 ? new Float64Array(qt(e.view.buffer, e.view.byteOffset + e.offset, t * 8)) : new Float64Array(e.view.buffer, e.view.byteOffset + e.offset, t);
    return e.offset += t * 8, n;
  }
  function ks(e, t) {
    let n = new Array(t);
    for (let r = 0; r < t; r++) {
      let i = e.view.getUint32(e.offset, true);
      e.offset += 4, n[r] = new Uint8Array(e.view.buffer, e.view.byteOffset + e.offset, i), e.offset += i;
    }
    return n;
  }
  function qs(e, t, n) {
    let r = new Array(t);
    for (let i = 0; i < t; i++) r[i] = new Uint8Array(e.view.buffer, e.view.byteOffset + e.offset, n), e.offset += n;
    return r;
  }
  function qt(e, t, n) {
    let r = new ArrayBuffer(n);
    return new Uint8Array(r).set(new Uint8Array(e, t, n)), r;
  }
  var Vs = [0, 255, 65535, 16777215, 4294967295];
  function oi(e, t, n, r, i) {
    for (let o = 0; o < i; o++) n[r + o] = e[t + o];
  }
  function si(e, t) {
    let n = e.byteLength, r = t.byteLength, i = 0, o = 0;
    for (; i < n; ) {
      let s = e[i];
      if (i++, s < 128) break;
    }
    if (r && i >= n) throw new Error("invalid snappy length header");
    for (; i < n; ) {
      let s = e[i], f = 0;
      if (i++, i >= n) throw new Error("missing eof marker");
      if ((s & 3) === 0) {
        let c = (s >>> 2) + 1;
        if (c > 60) {
          if (i + 3 >= n) throw new Error("snappy error literal pos + 3 >= inputLength");
          let a = c - 60;
          c = e[i] + (e[i + 1] << 8) + (e[i + 2] << 16) + (e[i + 3] << 24), c = (c & Vs[a]) + 1, i += a;
        }
        if (i + c > n) throw new Error("snappy error literal exceeds input length");
        oi(e, i, t, o, c), i += c, o += c;
      } else {
        let c = 0;
        switch (s & 3) {
          case 1:
            f = (s >>> 2 & 7) + 4, c = e[i] + (s >>> 5 << 8), i++;
            break;
          case 2:
            if (n <= i + 1) throw new Error("snappy error end of input");
            f = (s >>> 2) + 1, c = e[i] + (e[i + 1] << 8), i += 2;
            break;
          case 3:
            if (n <= i + 3) throw new Error("snappy error end of input");
            f = (s >>> 2) + 1, c = e[i] + (e[i + 1] << 8) + (e[i + 2] << 16) + (e[i + 3] << 24), i += 4;
            break;
          default:
            break;
        }
        if (c === 0 || isNaN(c)) throw new Error(`invalid offset ${c} pos ${i} inputLength ${n}`);
        if (c > o) throw new Error("cannot copy from before start of buffer");
        oi(t, o - c, t, o, f), o += f;
      }
    }
    if (o !== r) throw new Error("premature end of input");
  }
  function fi(e, t, { type: n, element: r, schemaPath: i }) {
    let o = new DataView(e.buffer, e.byteOffset, e.byteLength), s = { view: o, offset: 0 }, f, c = Gs(s, t, i), { definitionLevels: a, numNulls: u } = Ws(s, t, i), l = t.num_values - u;
    if (t.encoding === "PLAIN") f = dt(s, n, l, r.type_length);
    else if (t.encoding === "PLAIN_DICTIONARY" || t.encoding === "RLE_DICTIONARY" || t.encoding === "RLE") {
      let d = n === "BOOLEAN" ? 1 : o.getUint8(s.offset++);
      d ? (f = new Array(l), n === "BOOLEAN" ? (Ie(s, d, f), f = f.map((A) => !!A)) : Ie(s, d, f, o.byteLength - s.offset)) : f = new Uint8Array(l);
    } else if (t.encoding === "BYTE_STREAM_SPLIT") f = Pn(s, l, n, r.type_length);
    else if (t.encoding === "ALP") f = Rn(s, l, n);
    else if (t.encoding === "DELTA_BINARY_PACKED") f = n === "INT32" ? new Int32Array(l) : new BigInt64Array(l), Xe(s, l, f);
    else if (t.encoding === "DELTA_LENGTH_BYTE_ARRAY") f = new Array(l), Nn(s, l, f);
    else if (t.encoding === "DELTA_BYTE_ARRAY") f = new Array(l), On(s, l, f);
    else throw new Error(`parquet unsupported encoding: ${t.encoding}`);
    return { definitionLevels: a, repetitionLevels: c, dataPage: f };
  }
  function Gs(e, t, n) {
    let r = En(n), i = Wt(r, t.num_values);
    return r && Ie(e, Gt(r), i), i;
  }
  function Ws(e, t, n) {
    let r = Ue(n);
    if (!r) return { definitionLevels: new Uint8Array(0), numNulls: 0 };
    let i = Wt(r, t.num_values);
    Ie(e, Gt(r), i);
    let o = t.num_values;
    for (let s = 0; s < i.length; s++) i[s] === r && o--;
    return { definitionLevels: i, numNulls: o };
  }
  function Vt(e, t, n, r) {
    let i, o = r == null ? void 0 : r[n];
    if (n === "UNCOMPRESSED") i = e;
    else if (o) i = o(e, t);
    else if (n === "SNAPPY") i = new Uint8Array(t), si(e, i);
    else throw new Error(`parquet unsupported compression codec: ${n}`);
    if ((i == null ? void 0 : i.length) !== t) throw new Error(`parquet decompressed page length ${i == null ? void 0 : i.length} does not match header ${t}`);
    return i;
  }
  function ai(e, t, n) {
    let i = { view: new DataView(e.buffer, e.byteOffset, e.byteLength), offset: 0 }, { type: o, element: s, schemaPath: f, codec: c, compressors: a } = n, u = t.data_page_header_v2;
    if (!u) throw new Error("parquet data page header v2 is undefined");
    let l = zs(i, u, f);
    i.offset = u.repetition_levels_byte_length;
    let d = Hs(i, u, f), A = t.uncompressed_page_size - u.definition_levels_byte_length - u.repetition_levels_byte_length, p = e.subarray(i.offset);
    u.is_compressed !== false && A && (p = Vt(p, A, c, a));
    let m = new DataView(p.buffer, p.byteOffset, p.byteLength), h = { view: m, offset: 0 }, y, g = u.num_values - u.num_nulls;
    if (d.length && !Ce(f)) {
      let I = Ue(f);
      g = 0;
      for (let x = 0; x < d.length; x++) d[x] === I && g++;
    }
    if (u.encoding === "PLAIN") y = dt(h, o, g, s.type_length);
    else if (u.encoding === "RLE") y = new Array(g), Ie(h, 1, y), y = y.map((I) => !!I);
    else if (u.encoding === "PLAIN_DICTIONARY" || u.encoding === "RLE_DICTIONARY") {
      let I = m.getUint8(h.offset++);
      y = new Array(g), Ie(h, I, y, A - 1);
    } else if (u.encoding === "DELTA_BINARY_PACKED") y = o === "INT32" ? new Int32Array(g) : new BigInt64Array(g), Xe(h, g, y);
    else if (u.encoding === "DELTA_LENGTH_BYTE_ARRAY") y = new Array(g), Nn(h, g, y);
    else if (u.encoding === "DELTA_BYTE_ARRAY") y = new Array(g), On(h, g, y);
    else if (u.encoding === "BYTE_STREAM_SPLIT") y = Pn(h, g, o, s.type_length);
    else if (u.encoding === "ALP") y = Rn(h, g, o);
    else throw new Error(`parquet unsupported encoding: ${u.encoding}`);
    return { definitionLevels: d, repetitionLevels: l, dataPage: y };
  }
  function zs(e, t, n) {
    let r = En(n), i = Wt(r, t.num_values);
    return r && Ie(e, Gt(r), i, t.repetition_levels_byte_length), i;
  }
  function Hs(e, t, n) {
    let r = Ue(n), i = Wt(r, t.num_values);
    return r && Ie(e, Gt(r), i, t.definition_levels_byte_length), i;
  }
  function Gt(e) {
    return 32 - Math.clz32(e);
  }
  function Wt(e, t) {
    return e > 255 ? new Uint32Array(t) : new Uint8Array(e ? t : 0);
  }
  function Fn(e, { groupStart: t, selectStart: n, selectEnd: r }, i, o) {
    var _a3;
    let { pathInSchema: s, schemaPath: f } = i, c = Ce(f), a = [], u = [], l = [], d = o && Ue(f), A = [], p = [], m = [], h = 0;
    function y(B) {
      if (!o || B === h) return;
      let w = { data: A, skipped: h, definitionLevels: zt(p), repetitionLevels: zt(m) }, b = /* @__PURE__ */ new Map([[s.join("."), w]]), L = kt(f[1], b, i.parsers, h, B, f);
      o({ pathInSchema: s, columnData: L, rowStart: t + h, rowEnd: t + B }), h = B, A = [], p = [], m = [];
    }
    let g, I = 0, x = 0;
    for (; (c ? I < r : e.offset < e.view.byteLength - 1) && !(e.offset >= e.view.byteLength - 1); ) {
      let B = Zs(e);
      if (B.type === "DICTIONARY_PAGE") {
        let { data: b } = ci(e, B, i, g, 0);
        b && (g = yn(b, i));
        continue;
      }
      let w = ci(e, B, i, g, n - I);
      if (w.skipped) a.length || (x += w.skipped, h = x), I += w.skipped;
      else if (c && ((_a3 = w.data) == null ? void 0 : _a3.length)) a.push(w.data), I += w.data.length, o == null ? void 0 : o({ pathInSchema: s, columnData: w.data, rowStart: t + I - w.data.length, rowEnd: t + I });
      else if (w.data && w.definitionLevels && w.repetitionLevels) {
        a.push(w.data), u.push(w.definitionLevels), l.push(w.repetitionLevels);
        let b = w.repetitionLevels.length ? 0 : w.definitionLevels.length || w.data.length;
        for (let L = 0; L < w.repetitionLevels.length; L++) w.repetitionLevels[L] || b++;
        if (I += b, o) {
          let { data: L, definitionLevels: C, repetitionLevels: R } = w, O = B.type === "DATA_PAGE" && e.offset < e.view.byteLength - 1 ? R.lastIndexOf(0) : -1;
          if (O >= 0) {
            let P = L.length;
            for (let S = O; S < C.length; S++) C[S] === d && P--;
            A.push(L.slice(0, P)), p.push(C.subarray(0, O)), m.push(R.subarray(0, O)), y(I - 1), A.push(L.slice(P)), p.push(C.subarray(O)), m.push(R.subarray(O));
          } else A.push(L), p.push(C), m.push(R), (!R.length || B.type === "DATA_PAGE_V2") && y(I);
        }
      }
    }
    return c ? { data: a, skipped: x } : (y(I), { data: a, skipped: x, numRows: I - x, definitionLevels: zt(u), repetitionLevels: zt(l) });
  }
  function zt(e) {
    if (e.length === 1) return e[0];
    let t = 0;
    for (let i of e) t += i.length;
    let n = e[0] instanceof Uint32Array ? new Uint32Array(t) : new Uint8Array(t), r = 0;
    for (let i of e) n.set(i, r), r += i.length;
    return n;
  }
  function ci(e, t, n, r, i) {
    let { type: o, element: s, schemaPath: f, codec: c, compressors: a } = n, u = new Uint8Array(e.view.buffer, e.view.byteOffset + e.offset, t.compressed_page_size);
    if (e.offset += t.compressed_page_size, t.type === "DATA_PAGE") {
      let l = t.data_page_header;
      if (!l) throw new Error("parquet data page header is undefined");
      if (i > l.num_values && Ce(f)) return { skipped: l.num_values };
      let d = Vt(u, Number(t.uncompressed_page_size), c, a), { definitionLevels: A, repetitionLevels: p, dataPage: m } = fi(d, l, n), h = mn(m, r, l.encoding, n);
      return li(h, A, p, f);
    } else if (t.type === "DATA_PAGE_V2") {
      let l = t.data_page_header_v2;
      if (!l) throw new Error("parquet data page header v2 is undefined");
      if (i > l.num_rows) return { skipped: l.num_rows };
      let { definitionLevels: d, repetitionLevels: A, dataPage: p } = ai(u, t, n), m = mn(p, r, l.encoding, n);
      return li(m, d, A, f);
    } else if (t.type === "DICTIONARY_PAGE") {
      let l = t.dictionary_page_header;
      if (!l) throw new Error("parquet dictionary page header is undefined");
      let d = Vt(u, Number(t.uncompressed_page_size), c, a), A = { view: new DataView(d.buffer, d.byteOffset, d.byteLength), offset: 0 };
      return { skipped: 0, data: dt(A, o, l.num_values, s.type_length) };
    } else throw new Error(`parquet unsupported page type: ${t.type}`);
  }
  function li(e, t, n, r) {
    if (!Ce(r)) return { skipped: 0, data: e, definitionLevels: t, repetitionLevels: n };
    if (e.length === t.length || !t.length) return { skipped: 0, data: e };
    let i = new Array(t.length), o = 0;
    for (let s = 0; s < i.length; s++) i[s] = t[s] ? e[o++] : null;
    return { skipped: 0, data: i };
  }
  function Zs(e) {
    let t = de(e), n = Te[t.field_1], r = t.field_2, i = t.field_3, o = t.field_4, s = t.field_5 && { num_values: t.field_5.field_1, encoding: Z[t.field_5.field_2], definition_level_encoding: Z[t.field_5.field_3], repetition_level_encoding: Z[t.field_5.field_4], statistics: ui(t.field_5.field_5) }, f = t.field_6, c = t.field_7 && { num_values: t.field_7.field_1, encoding: Z[t.field_7.field_2], is_sorted: t.field_7.field_3 }, a = t.field_8 && { num_values: t.field_8.field_1, num_nulls: t.field_8.field_2, num_rows: t.field_8.field_3, encoding: Z[t.field_8.field_4], definition_levels_byte_length: t.field_8.field_5, repetition_levels_byte_length: t.field_8.field_6, is_compressed: t.field_8.field_7 === void 0 ? true : t.field_8.field_7, statistics: ui(t.field_8.field_8) };
    return { type: n, uncompressed_page_size: r, compressed_page_size: i, crc: o, data_page_header: s, index_page_header: f, dictionary_page_header: c, data_page_header_v2: a };
  }
  function ui(e) {
    return e && { max: e.field_1, min: e.field_2, null_count: e.field_3, distinct_count: e.field_4, max_value: e.field_5, min_value: e.field_6, is_max_value_exact: e.field_7, is_min_value_exact: e.field_8 };
  }
  function pi(e, t) {
    let n = [], r = t.chunks.filter((s) => "pageLocations" in s || "offsetIndex" in s), i = Promise.all(r.map(async (s) => {
      if ("pageLocations" in s) return di(t, s, s.pageLocations);
      if (!("offsetIndex" in s)) throw new Error("parquet expected offset index");
      let f = await e.file.slice(s.offsetIndex.startByte, s.offsetIndex.endByte), c = ft({ view: new DataView(f), offset: 0 }).page_locations;
      return di(t, s, c);
    })).then((s) => {
      let f = s.flatMap((a) => a.fetches);
      return { file: je(e.file, { fetches: Ke(f, 0, Ze) }), selections: s };
    }), o = 0;
    for (let s of t.chunks) {
      let { path_in_schema: f } = s.columnMetadata, { schemaPath: c } = s, a = { pathInSchema: f, element: c[c.length - 1].element, schemaPath: c, ...e, ...s.columnMetadata, parsers: { ...ye, ...e.parsers } }, { startByte: u, endByte: l } = s.range;
      if ("pageLocations" in s || "offsetIndex" in s) {
        let d = o++;
        n.push({ pathInSchema: f, data: i.then(({ file: A, selections: p }) => Ks({ ...e, file: A }, t, p[d], a)) });
      } else n.push({ pathInSchema: f, data: Promise.resolve(e.file.slice(u, l)).then((d) => {
        let A = { view: new DataView(d), offset: 0 };
        return Fn(A, t, a, e.onPage);
      }) });
    }
    return { groupStart: t.groupStart, groupRows: t.groupRows, selectStart: t.selectStart, selectEnd: t.selectEnd, asyncColumns: n };
  }
  function di(e, t, n) {
    let { data_page_offset: r, dictionary_page_offset: i } = t.columnMetadata, { selectStart: o, selectEnd: s } = e, { startByte: f, endByte: c } = t.range, a = -1, u = i || r < n[0].offset;
    for (let d = 0; d < n.length; d++) {
      let A = n[d], p = Number(A.first_row_index), m = d + 1 < n.length ? Number(n[d + 1].first_row_index) : e.groupRows;
      a < 0 && m > o && (f = Number(A.offset), a = p), p < s && (c = Number(A.offset) + A.compressed_page_size);
    }
    if (a < 0 && (a = 0), !u) return { skipped: a, fetches: [{ startByte: f, endByte: c }] };
    if (!a) return { skipped: a, fetches: [{ startByte: t.range.startByte, endByte: c }] };
    let l = { startByte: t.range.startByte, endByte: Number(n[0].offset) };
    return { skipped: a, fetches: [l, { startByte: f, endByte: c }] };
  }
  async function Ks(e, t, { skipped: n, fetches: r }, i) {
    let o;
    if (r.length > 1) {
      let [a, u] = r, l = a.endByte - a.startByte, [d, A] = await Promise.all([e.file.slice(a.startByte, a.endByte), e.file.slice(u.startByte, u.endByte)]), p = new Uint8Array(l + A.byteLength);
      p.set(new Uint8Array(d, 0, l)), p.set(new Uint8Array(A), l), o = new DataView(p.buffer);
    } else o = new DataView(await e.file.slice(r[0].startByte, r[0].endByte));
    let s = { view: o, offset: 0 }, f = n ? { ...t, groupStart: t.groupStart + n, selectStart: t.selectStart - n, selectEnd: t.selectEnd - n } : t, c = Fn(s, f, i, e.onPage);
    return { ...c, skipped: n + c.skipped };
  }
  async function Mn({ asyncColumns: e }, t, n, r, i) {
    let o = await Promise.all(e.map((l) => l.data.then(({ skipped: d, data: A }) => ({ skipped: d, data: Tn(A) })))), s = n - t;
    if (i === "object") {
      let l = Array(s);
      for (let d = 0; d < s; d++) {
        let A = {};
        for (let p = 0; p < e.length; p++) {
          let { data: m, skipped: h } = o[p];
          A[e[p].pathInSchema[0]] = m[t + d - h];
        }
        l[d] = A;
      }
      return l;
    }
    let f = e.map((l) => l.pathInSchema[0]).filter((l) => !r || r.includes(l)), c = r != null ? r : f, a = c.map((l) => e.findIndex((d) => d.pathInSchema[0] === l)), u = Array(s);
    for (let l = 0; l < s; l++) {
      let d = Array(e.length);
      for (let A = 0; A < c.length; A++) {
        let p = a[A];
        if (p < 0) throw new Error(`parquet column not found: ${c[A]}`);
        let { data: m, skipped: h } = o[p];
        d[A] = m[t + l - h];
      }
      u[l] = d;
    }
    return u;
  }
  function Dn(e, t, n) {
    let { asyncColumns: r } = e, i = { ...ye, ...n }, o = [];
    for (let s of t.children) {
      let f = r.filter((c) => c.pathInSchema[0] === s.element.name);
      if (f.length) {
        if (Ce([t, s])) {
          o.push(f[0]);
          continue;
        }
        o.push({ pathInSchema: s.path, data: Promise.all(f.map((c) => c.data)).then((c) => {
          var _a3, _b, _c;
          let a = /* @__PURE__ */ new Map(), u = (_a3 = e.selectStart) != null ? _a3 : 0, l = (_b = e.selectEnd) != null ? _b : 1 / 0;
          for (let d = 0; d < f.length; d++) {
            let A = c[d];
            a.set(f[d].pathInSchema.join("."), A), u = Math.max(u, A.skipped), l = Math.min(l, A.skipped + ((_c = A.numRows) != null ? _c : 0));
          }
          return { data: [kt(s, a, i, u, l)], skipped: u };
        }) });
      }
    }
    return { ...e, asyncColumns: o };
  }
  async function Ai(e) {
    let t = await js(e);
    return { options: t, plan: Vr(t) };
  }
  async function js(e) {
    var _a3;
    let t = (_a3 = e.metadata) != null ? _a3 : await st(e.file, e), n = oe(t).children.map((s) => s.element.name), i = vt(e.filter).filter((s) => !n.includes(s));
    if (i.length) throw new Error(`parquet filter columns not found: ${i.join(", ")}`);
    if (e.columns) {
      let s = e.columns.filter((f) => !n.includes(f));
      if (s.length) throw new Error(`parquet column not found: ${s[0]}`);
    }
    let o = { ...e, metadata: t };
    return o = await Js(o), o = await Xs(o), o;
  }
  function hi(e, t) {
    let n = { ...e, file: je(e.file, t) };
    return t.groups.map((r) => pi(n, r));
  }
  async function Js(e) {
    if (!e.useBloomFilters || !e.filter || !e.metadata) return e;
    let t = oe(e.metadata), n = {};
    for (let i of t.children) n[i.element.name] = i.element;
    let r = await zr({ file: e.file, metadata: e.metadata, filter: e.filter, filterStrict: e.filterStrict, rowStart: e.rowStart, rowEnd: e.rowEnd });
    return { ...e, bloomFiltersByGroup: r, schemaElements: n };
  }
  async function Xs(e) {
    if (!e.usePageIndex || !e.filter || !e.metadata) return e;
    let { pageRangesByGroup: t, pageLocationsByGroup: n } = await Hr({ file: e.file, metadata: e.metadata, filter: e.filter, filterStrict: e.filterStrict, rowStart: e.rowStart, rowEnd: e.rowEnd, columns: e.columns, bloomFiltersByGroup: e.bloomFiltersByGroup, schemaElements: e.schemaElements, parsers: e.parsers });
    return { ...e, pageRangesByGroup: t, pageLocationsByGroup: n };
  }
  var gi = /* @__PURE__ */ Symbol("rowIndex");
  async function Ht(e) {
    var _a3, _b, _c;
    (_a3 = e.metadata) != null ? _a3 : e.metadata = await st(e.file, e);
    let { rowStart: t = 0, rowEnd: n, columns: r, onChunk: i, onComplete: o, rowFormat: s, filter: f, filterStrict: c = true } = e;
    if (f && s !== "object") throw new Error('parquet filter requires rowFormat: "object"');
    if (e.includeRowIndex && s !== "object") throw new Error('parquet includeRowIndex requires rowFormat: "object"');
    let a = vt(f), u = r;
    if (r && a.length) {
      let g = new Set(r), I = a.filter((x) => !g.has(x));
      I.length && (u = [...r, ...I]);
    }
    let l = u === r ? e : { ...e, columns: u }, d = await Ai(l), A = d.options, p = u !== r, m = hi(A, d.plan);
    if (!o && !i) {
      await vn(m);
      return;
    }
    if (!A.metadata) throw new Error("parquet requires metadata");
    let h = oe(A.metadata), y = m.map((g) => Dn(g, h, e.parsers));
    if (i) for (let g of y) for (let I of g.asyncColumns) I.data.then(({ data: x, skipped: B }) => {
      let w = g.groupStart + B;
      for (let b of x) i({ columnName: I.pathInSchema[0], columnData: b, rowStart: w, rowEnd: w + b.length }), w += b.length;
    }, () => {
    });
    if (o) {
      await vn(y);
      let g = [];
      for (let I of y) {
        let x = (_b = I.selectStart) != null ? _b : Math.max(t - I.groupStart, 0), B = (_c = I.selectEnd) != null ? _c : Math.min((n != null ? n : 1 / 0) - I.groupStart, I.groupRows), w = s === "object" ? await Mn(I, x, B, u, "object") : await Mn(I, x, B, r, "array");
        if (e.includeRowIndex) for (let b = 0; b < w.length; b++) Object.defineProperty(w[b], gi, { value: I.groupStart + x + b });
        if (f) {
          for (let b of w) if (_e(b, f, c)) {
            if (p && r) for (let L of a) r.includes(L) || delete b[L];
            g.push(b);
          }
        } else Ln(g, w);
      }
      o(g);
    } else await vn(y);
  }
  async function vn(e) {
    let t = e.flatMap((i) => i.asyncColumns.map((o) => o.data)), r = (await Promise.allSettled(t)).find((i) => i.status === "rejected");
    if (r) throw r.reason;
  }
  function Yn(e) {
    return new Promise((t, n) => {
      Ht({ ...e, rowFormat: "object", onComplete: t }).catch(n);
    });
  }
  var $s = ArrayBuffer, q = Uint8Array, Zt = Uint16Array, ef = Int16Array;
  var Kt = Int32Array, Qn = function(e, t, n) {
    if (q.prototype.slice) return q.prototype.slice.call(e, t, n);
    (t == null || t < 0) && (t = 0), (n == null || n > e.length) && (n = e.length);
    var r = new q(n - t);
    return r.set(e.subarray(t, n)), r;
  }, At = function(e, t, n, r) {
    if (q.prototype.fill) return q.prototype.fill.call(e, t, n, r);
    for ((n == null || n < 0) && (n = 0), (r == null || r > e.length) && (r = e.length); n < r; ++n) e[n] = t;
    return e;
  }, tf = function(e, t, n, r) {
    if (q.prototype.copyWithin) return q.prototype.copyWithin.call(e, t, n, r);
    for ((n == null || n < 0) && (n = 0), (r == null || r > e.length) && (r = e.length); n < r; ) e[t++] = e[n++];
  };
  var nf = ["invalid zstd data", "window size too large (>2046MB)", "invalid block type", "FSE accuracy too high", "match distance too far back", "unexpected EOF"], G = function(e, t, n) {
    var r = new Error(t || nf[e]);
    if (r.code = e, Error.captureStackTrace && Error.captureStackTrace(r, G), !n) throw r;
    return r;
  }, mi = function(e, t, n) {
    for (var r = 0, i = 0; r < n; ++r) i |= e[t++] << (r << 3);
    return i;
  }, rf = function(e, t) {
    return (e[t] | e[t + 1] << 8 | e[t + 2] << 16 | e[t + 3] << 24) >>> 0;
  }, of = function(e, t) {
    var n = e[0] | e[1] << 8 | e[2] << 16;
    if (n == 3126568 && e[3] == 253) {
      var r = e[4], i = r >> 5 & 1, o = r >> 2 & 1, s = r & 3, f = r >> 6;
      r & 8 && G(0);
      var c = 6 - i, a = s == 3 ? 4 : s, u = mi(e, c, a);
      c += a;
      var l = f ? 1 << f : i, d = mi(e, c, l) + (f == 1 && 256), A = d;
      if (!i) {
        var p = 1 << 10 + (e[5] >> 3);
        A = p + (p >> 3) * (e[5] & 7);
      }
      A > 2145386496 && G(1);
      var m = new q((t == 1 ? d || A : t ? 0 : A) + 12);
      return m[0] = 1, m[4] = 4, m[8] = 8, { b: c + l, y: 0, l: 0, d: u, w: t && t != 1 ? t : m.subarray(12), e: A, o: new Kt(m.buffer, 0, 3), u: d, c: o, m: Math.min(131072, A) };
    } else if ((n >> 4 | e[3] << 20) == 25481893) return rf(e, 4) + 8;
    G(0);
  }, ve = function(e) {
    for (var t = 0; 1 << t <= e; ++t) ;
    return t - 1;
  }, ht = function(e, t, n) {
    var r = (t << 3) + 4, i = (e[t] & 15) + 5;
    i > n && G(3);
    for (var o = 1 << i, s = o, f = -1, c = -1, a = -1, u = o, l = new $s(512 + (o << 2)), d = new ef(l, 0, 256), A = new Zt(l, 0, 256), p = new Zt(l, 512, o), m = 512 + (o << 1), h = new q(l, m, o), y = new q(l, m + o); f < 255 && s > 0; ) {
      var g = ve(s + 1), I = r >> 3, x = (1 << g + 1) - 1, B = (e[I] | e[I + 1] << 8 | e[I + 2] << 16) >> (r & 7) & x, w = (1 << g) - 1, b = x - s - 1, L = B & w;
      if (L < b ? (r += g, B = L) : (r += g + 1, B > w && (B -= b)), d[++f] = --B, B == -1 ? (s += B, h[--u] = f) : s -= B, !B) do {
        var C = r >> 3;
        c = (e[C] | e[C + 1] << 8) >> (r & 7) & 3, r += 2, f += c;
      } while (c == 3);
    }
    (f > 255 || s) && G(0);
    for (var R = 0, O = (o >> 1) + (o >> 3) + 3, P = o - 1, S = 0; S <= f; ++S) {
      var _ = d[S];
      if (_ < 1) {
        A[S] = -_;
        continue;
      }
      for (a = 0; a < _; ++a) {
        h[R] = S;
        do
          R = R + O & P;
        while (R >= u);
      }
    }
    for (R && G(0), a = 0; a < o; ++a) {
      var U = A[h[a]]++, F = y[a] = i - ve(U);
      p[a] = (U << F) - o;
    }
    return [r + 7 >> 3, { b: i, s: h, n: y, t: p }];
  }, sf = function(e, t) {
    var n = 0, r = -1, i = new q(292), o = e[t], s = i.subarray(0, 256), f = i.subarray(256, 268), c = new Zt(i.buffer, 268);
    if (o < 128) {
      var a = ht(e, t + 1, 6), u = a[0], l = a[1];
      t += o;
      var d = u << 3, A = e[t];
      A || G(0);
      for (var p = 0, m = 0, h = l.b, y = h, g = (++t << 3) - 8 + ve(A); g -= h, !(g < d); ) {
        var I = g >> 3;
        if (p += (e[I] | e[I + 1] << 8) >> (g & 7) & (1 << h) - 1, s[++r] = l.s[p], g -= y, g < d) break;
        I = g >> 3, m += (e[I] | e[I + 1] << 8) >> (g & 7) & (1 << y) - 1, s[++r] = l.s[m], h = l.n[p], p = l.t[p], y = l.n[m], m = l.t[m];
      }
      ++r > 255 && G(0);
    } else {
      for (r = o - 127; n < r; n += 2) {
        var x = e[++t];
        s[n] = x >> 4, s[n + 1] = x & 15;
      }
      ++t;
    }
    var B = 0;
    for (n = 0; n < r; ++n) {
      var w = s[n];
      w > 11 && G(0), B += w && 1 << w - 1;
    }
    var b = ve(B) + 1, L = 1 << b, C = L - B;
    for (C & C - 1 && G(0), s[r++] = ve(C) + 1, n = 0; n < r; ++n) {
      var w = s[n];
      ++f[s[n] = w && b + 1 - w];
    }
    var R = new q(L << 1), O = R.subarray(0, L), P = R.subarray(L);
    for (c[b] = 0, n = b; n > 0; --n) {
      var S = c[n];
      At(P, n, S, c[n - 1] = S + f[n] * (1 << b - n));
    }
    for (c[0] != L && G(0), n = 0; n < r; ++n) {
      var _ = s[n];
      if (_) {
        var U = c[_];
        At(O, n, U, c[_] = U + (1 << b - _));
      }
    }
    return [t, { n: P, b, s: O }];
  }, ff = ht(new q([81, 16, 99, 140, 49, 198, 24, 99, 12, 33, 196, 24, 99, 102, 102, 134, 70, 146, 4]), 0, 6)[1], af = ht(new q([33, 20, 196, 24, 99, 140, 33, 132, 16, 66, 8, 33, 132, 16, 66, 8, 33, 68, 68, 68, 68, 68, 68, 68, 68, 36, 9]), 0, 6)[1], cf = ht(new q([32, 132, 16, 66, 102, 70, 68, 68, 68, 68, 36, 73, 2]), 0, 5)[1], yi = function(e, t) {
    for (var n = e.length, r = new Kt(n), i = 0; i < n; ++i) r[i] = t, t += 1 << e[i];
    return r;
  }, kn = new q(new Kt([0, 0, 0, 0, 16843009, 50528770, 134678020, 202050057, 269422093]).buffer, 0, 36), lf = yi(kn, 0), qn = new q(new Kt([0, 0, 0, 0, 0, 0, 0, 0, 16843009, 50528770, 117769220, 185207048, 252579084, 16]).buffer, 0, 53), uf = yi(qn, 3), pt = function(e, t, n) {
    var r = e.length, i = t.length, o = e[r - 1], s = (1 << n.b) - 1, f = -n.b;
    o || G(0);
    for (var c = 0, a = n.b, u = (r << 3) - 8 + ve(o) - a, l = -1; u > f && l < i; ) {
      var d = u >> 3, A = (e[d] | e[d + 1] << 8 | e[d + 2] << 16) >> (u & 7);
      c = (c << a | A) & s, t[++l] = n.s[c], u -= a = n.n[c];
    }
    (u != f || l + 1 != i) && G(0);
  }, df = function(e, t, n) {
    var r = 6, i = t.length, o = i + 3 >> 2, s = o << 1, f = o + s;
    pt(e.subarray(r, r += e[0] | e[1] << 8), t.subarray(0, o), n), pt(e.subarray(r, r += e[2] | e[3] << 8), t.subarray(o, s), n), pt(e.subarray(r, r += e[4] | e[5] << 8), t.subarray(s, f), n), pt(e.subarray(r), t.subarray(f), n);
  }, pf = function(e, t, n) {
    var r, i = t.b, o = e[i], s = o >> 1 & 3;
    t.l = o & 1;
    var f = o >> 3 | e[i + 1] << 5 | e[i + 2] << 13, c = (i += 3) + f;
    if (s == 1) return i >= e.length ? void 0 : (t.b = i + 1, n ? (At(n, e[i], t.y, t.y += f), n) : At(new q(f), e[i]));
    if (!(c > e.length)) {
      if (s == 0) return t.b = c, n ? (n.set(e.subarray(i, c), t.y), t.y += f, n) : Qn(e, i, c);
      if (s == 2) {
        var a = e[i], u = a & 3, l = a >> 2 & 3, d = a >> 4, A = 0, p = 0;
        u < 2 ? l & 1 ? d |= e[++i] << 4 | (l & 2 && e[++i] << 12) : d = a >> 3 : (p = l, l < 2 ? (d |= (e[++i] & 63) << 4, A = e[i] >> 6 | e[++i] << 2) : l == 2 ? (d |= e[++i] << 4 | (e[++i] & 3) << 12, A = e[i] >> 2 | e[++i] << 6) : (d |= e[++i] << 4 | (e[++i] & 63) << 12, A = e[i] >> 6 | e[++i] << 2 | e[++i] << 10)), ++i;
        var m = n ? n.subarray(t.y, t.y + t.m) : new q(t.m), h = m.length - d;
        if (u == 0) m.set(e.subarray(i, i += d), h);
        else if (u == 1) At(m, e[i++], h);
        else {
          var y = t.h;
          if (u == 2) {
            var g = sf(e, i);
            A += i - (i = g[0]), t.h = y = g[1];
          } else y || G(0);
          (p ? df : pt)(e.subarray(i, i += A), m.subarray(h), y);
        }
        var I = e[i++];
        if (I) {
          I == 255 ? I = (e[i++] | e[i++] << 8) + 32512 : I > 127 && (I = I - 128 << 8 | e[i++]);
          var x = e[i++];
          x & 3 && G(0);
          for (var B = [af, cf, ff], w = 2; w > -1; --w) {
            var b = x >> (w << 1) + 2 & 3;
            if (b == 1) {
              var L = new q([0, 0, e[i++]]);
              B[w] = { s: L.subarray(2, 3), n: L.subarray(0, 1), t: new Zt(L.buffer, 0, 1), b: 0 };
            } else b == 2 ? (r = ht(e, i, 9 - (w & 1)), i = r[0], B[w] = r[1]) : b == 3 && (t.t || G(0), B[w] = t.t[w]);
          }
          var C = t.t = B, R = C[0], O = C[1], P = C[2], S = e[c - 1];
          S || G(0);
          var _ = (c << 3) - 8 + ve(S) - P.b, U = _ >> 3, F = 0, Y = (e[U] | e[U + 1] << 8) >> (_ & 7) & (1 << P.b) - 1;
          U = (_ -= O.b) >> 3;
          var H = (e[U] | e[U + 1] << 8) >> (_ & 7) & (1 << O.b) - 1;
          U = (_ -= R.b) >> 3;
          var D = (e[U] | e[U + 1] << 8) >> (_ & 7) & (1 << R.b) - 1;
          for (++I; --I; ) {
            var k = P.s[Y], fe = P.n[Y], te = R.s[D], le = R.n[D], N = O.s[H], J = O.n[H];
            U = (_ -= N) >> 3;
            var ee = 1 << N, X = ee + ((e[U] | e[U + 1] << 8 | e[U + 2] << 16 | e[U + 3] << 24) >>> (_ & 7) & ee - 1);
            U = (_ -= qn[te]) >> 3;
            var ne = uf[te] + ((e[U] | e[U + 1] << 8 | e[U + 2] << 16) >> (_ & 7) & (1 << qn[te]) - 1);
            U = (_ -= kn[k]) >> 3;
            var v = lf[k] + ((e[U] | e[U + 1] << 8 | e[U + 2] << 16) >> (_ & 7) & (1 << kn[k]) - 1);
            if (U = (_ -= fe) >> 3, Y = P.t[Y] + ((e[U] | e[U + 1] << 8) >> (_ & 7) & (1 << fe) - 1), U = (_ -= le) >> 3, D = R.t[D] + ((e[U] | e[U + 1] << 8) >> (_ & 7) & (1 << le) - 1), U = (_ -= J) >> 3, H = O.t[H] + ((e[U] | e[U + 1] << 8) >> (_ & 7) & (1 << J) - 1), X > 3) t.o[2] = t.o[1], t.o[1] = t.o[0], t.o[0] = X -= 3;
            else {
              var K = X - (v != 0);
              K ? (X = K == 3 ? t.o[0] - 1 : t.o[K], K > 1 && (t.o[2] = t.o[1]), t.o[1] = t.o[0], t.o[0] = X) : X = t.o[0];
            }
            for (var w = 0; w < v; ++w) m[F + w] = m[h + w];
            F += v, h += v;
            var $ = F - X;
            if ($ < 0) {
              var Q = -$, ae = t.e + $;
              Q > ne && (Q = ne);
              for (var w = 0; w < Q; ++w) m[F + w] = t.w[ae + w];
              F += Q, ne -= Q, $ = 0;
            }
            for (var w = 0; w < ne; ++w) m[F + w] = m[$ + w];
            F += ne;
          }
          if (F != h) for (; h < m.length; ) m[F++] = m[h++];
          else F = m.length;
          n ? t.y += F : m = Qn(m, 0, F);
        } else if (n) {
          if (t.y += d, h) for (var w = 0; w < d; ++w) m[w] = m[h + w];
        } else h && (m = Qn(m, h));
        return t.b = c, m;
      }
      G(2);
    }
  }, Af = function(e, t) {
    if (e.length == 1) return e[0];
    for (var n = new q(t), r = 0, i = 0; r < e.length; ++r) {
      var o = e[r];
      n.set(o, i), i += o.length;
    }
    return n;
  };
  function wi(e, t) {
    for (var n = [], r = +!t, i = 0, o = 0; e.length; ) {
      var s = of(e, r || t);
      if (typeof s == "object") {
        for (r ? (t = null, s.w.length == s.u && (n.push(t = s.w), o += s.u)) : (n.push(t), s.e = 0); !s.l; ) {
          var f = pf(e, s, t);
          f || G(5), t ? s.e = s.y : (n.push(f), o += f.length, tf(s.w, 0, f.length), s.w.set(f, s.w.length - f.length));
        }
        i = s.b + s.c * 4;
      } else i = s;
      e = e.subarray(i);
    }
    return Af(n, o);
  }
  function Vn() {
    let e = hf();
    return (t, n) => {
      let { memory: r, uncompress: i } = e.exports, o = 68e3, s = o + t.byteLength, f = o + t.byteLength + n;
      if (r.buffer.byteLength < f) {
        let l = r.buffer.byteLength / 65536, A = Math.ceil(f / 65536) - l;
        r.grow(A);
      }
      let c = new Uint8Array(r.buffer);
      c.set(t, o);
      let a = i(o, t.byteLength, s);
      if (a === -1) throw new Error("invalid snappy length header");
      if (a === -2) throw new Error("missing eof marker");
      if (a === -3) throw new Error("premature end of input");
      if (a) throw new Error(`failed to uncompress data ${a}`);
      return c.slice(s, s + n);
    };
  }
  function hf() {
    let e = atob(gf), t = new Uint8Array(e.length);
    for (let r = 0; r < e.length; r += 1) t[r] = e.charCodeAt(r);
    let n = new WebAssembly.Module(t);
    return new WebAssembly.Instance(n);
  }
  var gf = "AGFzbQEAAAABEANgAABgA39/fwF/YAF/AX8DBgUAAQEBAgUDAQACBj8KfwFBoIwEC38AQYAIC38AQaAMC38AQaAMC38AQaCMBAt/AEGACAt/AEGgjAQLfwBBgIAIC38AQQALfwBBAQsHwQEOBm1lbW9yeQIAEV9fd2FzbV9jYWxsX2N0b3JzAAAGbWVtY3B5AAEHbWVtbW92ZQACCnVuY29tcHJlc3MAAwxfX2Rzb19oYW5kbGUDAQpfX2RhdGFfZW5kAwILX19zdGFja19sb3cDAwxfX3N0YWNrX2hpZ2gDBA1fX2dsb2JhbF9iYXNlAwULX19oZWFwX2Jhc2UDBgpfX2hlYXBfZW5kAwcNX19tZW1vcnlfYmFzZQMIDF9fdGFibGVfYmFzZQMJCuASBQIAC8sBAQN/AkAgAkUNAAJAAkAgAkEHcSIDDQAgACEEIAIhBQwBCyAAIQQgAiEFA0AgBCABLQAAOgAAIARBAWohBCABQQFqIQEgBUF/aiEFIANBf2oiAw0ACwsgAkEISQ0AA0AgBCABLQAAOgAAIAQgAS0AAToAASAEIAEtAAI6AAIgBCABLQADOgADIAQgAS0ABDoABCAEIAEtAAU6AAUgBCABLQAGOgAGIAQgAS0ABzoAByAEQQhqIQQgAUEIaiEBIAVBeGoiBQ0ACwsgAAugAwEEfwJAIAAgAUYNAAJAAkAgACABSQ0AIAEgAmoiAyAASw0BCyACRQ0BAkACQCACQQdxIgMNACAAIQQgAiEFDAELIAAhBCACIQUDQCAEIAEtAAA6AAAgBEEBaiEEIAFBAWohASAFQX9qIQUgA0F/aiIDDQALCyACQQhJDQEDQCAEIAEtAAA6AAAgBCABLQABOgABIAQgAS0AAjoAAiAEIAEtAAM6AAMgBCABLQAEOgAEIAQgAS0ABToABSAEIAEtAAY6AAYgBCABLQAHOgAHIARBCGohBCABQQhqIQEgBUF4aiIFDQAMAgsLIAJFDQACQAJAIAJBA3EiBA0AIAAgAmohBiACIQUMAQsgAiEFA0AgBUF/aiIFIABqIgYgBSABaiIDLQAAOgAAIARBf2oiBA0ACwsgAkEESQ0AIAZBfGohASADQXxqIQQDQCABQQNqIARBA2otAAA6AAAgAUECaiAEQQJqLQAAOgAAIAFBAWogBEEBai0AADoAACABIAQtAAA6AAAgAUF8aiEBIARBfGohBCAFQXxqIgUNAAsLIAALswoBCX8jgICAgABBIGsiAySAgICAACADQQlqQgA3AAAgA0IANwIEIAMgA0EYajYCAEF/IQQCQCABRQ0AIAMgAUF/aiIFNgIcIAMgAEEBajYCGCAALAAAIgZB/wBxIQcCQCAGQX9KDQAgBUUNASADIAFBfmoiBTYCHCADIABBAmo2AhggACwAASIGQf8AcUEHdCAHciEHQX8hBCAGQX9KDQAgBUUNASADIAFBfWoiBTYCHCADIABBA2o2AhggACwAAiIGQf8AcUEOdCAHciEHQX8hBCAGQX9KDQAgBUUNASADIAFBfGoiBTYCHCADIABBBGo2AhggACwAAyIGQf8AcUEVdCAHciEHQX8hBCAGQX9KDQAgBUUNASADIAFBe2o2AhwgAyAAQQVqNgIYIAAsAAQiAUEASA0BIAFBHHQgB3IhBwsgAiAHaiEIAkACQCADEISAgIAADQAgAiEADAELIAMoAgQhASACIQADQAJAIAMoAgggAWtBBEoNACADIAE2AgQgAxCEgICAAEUNAiADKAIEIQELIAFBAWohBQJAAkAgAS0AACIGQQNxDQAgCCAAayEJIAMoAggiCiAFayEEIAZBAnYiC0EBaiEHAkAgBkE/Sw0AIARBEEkNACAJQRBIDQAgACABKAIBNgIAIAAgASgCBTYCBCAAIAEoAgk2AgggACABKAINNgIMIAAgB2ohACADKAIIIAUgB2oiAWtBBEoNAyADIAE2AgQgAxCEgICAAEUNBAwCCwJAAkAgBkHwAU8NACAFIQYMAQsgCiAFIAtBRWoiAWoiBmshBCABQQJ0QYCIgIAAaigCACAFKAIAcUEBaiEHCwJAIAcgBE0NAANAIAggAGsgBEkNBSAAIAYgBBCBgICAACEAIAMoAgAiASABKAIAIgkgAygCDCIFaiIGNgIAIAFBBGoiASABKAIAIgogBWsiATYCACADIAE2AgwgACAEaiEAIAFFDQUgAyAJIApqNgIIIAcgBGshByABIQQgByABSw0ACyAIIABrIQkLIAkgB0kNAyAAIAYgBxCBgICAACAHaiEAIAMoAgggBiAHaiIBa0EESg0CIAMgATYCBCADEISAgIAADQEMAwsgACACayAGQQF0QaCIgIAAai8BACIBQQt2IgpBAnRBgIiAgABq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";
  var mf = new Uint32Array([0, 1, 3, 7, 15, 31, 63, 127, 255, 511, 1023, 2047, 4095, 8191, 16383, 32767, 65535, 131071, 262143, 524287, 1048575, 2097151, 4194303, 8388607, 16777215]), Ee = (_a2 = class {
    constructor(t) {
      this.buf_ = new Uint8Array(8224), this.input_ = t, this.buf_ptr_ = 0, this.val_ = 0, this.pos_ = 0, this.bit_pos_ = 0, this.bit_end_pos_ = 0, this.eos_ = 0, this.reset();
    }
    reset() {
      this.buf_ptr_ = 0, this.val_ = 0, this.pos_ = 0, this.bit_pos_ = 0, this.bit_end_pos_ = 0, this.eos_ = 0, this.readMoreInput();
      for (let t = 0; t < 4; t++) this.val_ |= this.buf_[this.pos_] << 8 * t, this.pos_++;
      return this.bit_end_pos_ > 0;
    }
    readMoreInput() {
      if (!(this.bit_end_pos_ > 256)) if (this.eos_) {
        if (this.bit_pos_ > this.bit_end_pos_) throw new Error("Unexpected end of input " + this.bit_pos_ + " " + this.bit_end_pos_);
      } else {
        let t = this.buf_ptr_, n = this.input_.read(this.buf_, t, 4096);
        if (n < 0) throw new Error("Unexpected end of input");
        if (n < 4096) {
          this.eos_ = 1;
          for (let r = 0; r < 32; r++) this.buf_[t + n + r] = 0;
        }
        if (t === 0) {
          for (let r = 0; r < 32; r++) this.buf_[8192 + r] = this.buf_[r];
          this.buf_ptr_ = 4096;
        } else this.buf_ptr_ = 0;
        this.bit_end_pos_ += n << 3;
      }
    }
    fillBitWindow() {
      for (; this.bit_pos_ >= 8; ) this.val_ >>>= 8, this.val_ |= this.buf_[this.pos_ & 8191] << 24, this.pos_++, this.bit_pos_ = this.bit_pos_ - 8 >>> 0, this.bit_end_pos_ = this.bit_end_pos_ - 8 >>> 0;
    }
    readBits(t) {
      32 - this.bit_pos_ < t && this.fillBitWindow();
      let n = this.val_ >>> this.bit_pos_ & mf[t];
      return this.bit_pos_ += t, n;
    }
  }, __publicField(_a2, "READ_SIZE", 4096), __publicField(_a2, "IBUF_MASK", 8191), _a2);
  var yf = new Uint8Array([1, 2, 3, 4, 0, 5, 17, 6, 16, 7, 8, 9, 10, 11, 12, 13, 14, 15]), wf = new Uint16Array([256, 402, 436, 468, 500, 534, 566, 598, 630, 662, 694, 726, 758, 790, 822, 854, 886, 920, 952, 984, 1016, 1048, 1080]), M = class {
    constructor(t, n) {
      this.bits = t, this.value = n;
    }
  }, Ii = 16, $e = 15;
  function Ei(e, t) {
    let n = 1 << t - 1;
    for (; e & n; ) n >>= 1;
    return (e & n - 1) + n;
  }
  function Bi(e, t, n, r, i) {
    do
      r -= n, e[t + r] = new M(i.bits, i.value);
    while (r > 0);
  }
  function If(e, t, n) {
    let r = 1 << t - n;
    for (; t < $e && (r -= e[t], !(r <= 0)); ) ++t, r <<= 1;
    return t - n;
  }
  function xi(e, t, n, r, i) {
    let o = t, s = new Int32Array($e + 1), f = new Int32Array($e + 1), c = new Int32Array(i);
    for (let h = 0; h < i; h++) s[r[h]]++;
    f[1] = 0;
    for (let h = 1; h < $e; h++) f[h + 1] = f[h] + s[h];
    for (let h = 0; h < i; h++) r[h] !== 0 && (c[f[r[h]]++] = h);
    let a = n, u = 1 << a, l = u;
    if (f[$e] === 1) {
      for (let h = 0; h < l; ++h) e[t + h] = new M(0, c[0] & 65535);
      return l;
    }
    let d = 0, A = 0;
    for (let h = 1, y = 2; h <= n; ++h, y <<= 1) for (; s[h] > 0; --s[h]) {
      let g = new M(h & 255, c[A++] & 65535);
      Bi(e, t + d, y, u, g), d = Ei(d, h);
    }
    let p = l - 1, m = -1;
    for (let h = n + 1, y = 2; h <= $e; ++h, y <<= 1) for (; s[h] > 0; --s[h]) {
      (d & p) !== m && (t += u, a = If(s, h, n), u = 1 << a, l += u, m = d & p, e[o + m] = new M(a + n & 255, t - o - m & 65535));
      let g = new M(h - n & 255, c[A++] & 65535);
      Bi(e, t + (d >> n), y, u, g), d = Ei(d, h);
    }
    return l;
  }
  function et(e, t, n, r) {
    let i = new Uint8Array(e);
    r.readMoreInput();
    let o = r.readBits(2);
    if (o === 1) {
      let f = e - 1, c = 0, a = new Int32Array(4), u = r.readBits(2) + 1;
      for (; f; ) f >>= 1, c++;
      for (let l = 0; l < u; l++) a[l] = r.readBits(c) % e, i[a[l]] = 2;
      switch (i[a[0]] = 1, u) {
        case 1:
          break;
        case 3:
          if (a[0] === a[1] || a[0] === a[2] || a[1] === a[2]) throw new Error("[ReadHuffmanCode] invalid symbols");
          break;
        case 2:
          if (a[0] === a[1]) throw new Error("[ReadHuffmanCode] invalid symbols");
          i[a[1]] = 1;
          break;
        case 4:
          if (a[0] === a[1] || a[0] === a[2] || a[0] === a[3] || a[1] === a[2] || a[1] === a[3] || a[2] === a[3]) throw new Error("[ReadHuffmanCode] invalid symbols");
          r.readBits(1) ? (i[a[2]] = 3, i[a[3]] = 3) : i[a[0]] = 2;
          break;
      }
    } else {
      let f = new Uint8Array(18), c = 32, a = 0, u = [new M(2, 0), new M(2, 4), new M(2, 3), new M(3, 2), new M(2, 0), new M(2, 4), new M(2, 3), new M(4, 1), new M(2, 0), new M(2, 4), new M(2, 3), new M(3, 2), new M(2, 0), new M(2, 4), new M(2, 3), new M(4, 5)];
      for (let l = o; l < 18 && c > 0; l++) {
        let d = yf[l], A = 0;
        r.fillBitWindow(), A += r.val_ >>> r.bit_pos_ & 15, r.bit_pos_ += u[A].bits;
        let p = u[A].value;
        f[d] = p, p !== 0 && (c -= 32 >> p, a++);
      }
      if (!(a === 1 || c === 0)) throw new Error("[ReadHuffmanCode] invalid num_codes or space");
      Ef(f, e, i, r);
    }
    let s = xi(t, n, 8, i, e);
    if (!s) throw new Error("brotli BuildHuffmanTable failed");
    return s;
  }
  function xe(e, t, n) {
    n.fillBitWindow(), t += n.val_ >>> n.bit_pos_ & 255;
    let r = e[t].bits - 8;
    return r > 0 && (n.bit_pos_ += 8, t += e[t].value, t += n.val_ >>> n.bit_pos_ & (1 << r) - 1), n.bit_pos_ += e[t].bits, e[t].value;
  }
  function Ef(e, t, n, r) {
    let i = 0, o = 8, s = 0, f = 0, c = 32768, a = [];
    for (let u = 0; u < 32; u++) a.push(new M(0, 0));
    for (xi(a, 0, 5, e, 18); i < t && c > 0; ) {
      let u = 0;
      r.readMoreInput(), r.fillBitWindow(), u += r.val_ >>> r.bit_pos_ & 31, r.bit_pos_ += a[u].bits;
      let l = a[u].value & 255;
      if (l < Ii) s = 0, n[i++] = l, l !== 0 && (o = l, c -= 32768 >> l);
      else {
        let d = l - 14, A = 0;
        l === Ii && (A = o), f !== A && (s = 0, f = A);
        let p = s;
        s > 0 && (s -= 2, s <<= d), s += r.readBits(d) + 3;
        let m = s - p;
        if (i + m > t) throw new Error("[ReadHuffmanCodeLengths] symbol + repeat_delta > num_symbols");
        for (let h = 0; h < m; h++) n[i + h] = f;
        i += m, f !== 0 && (c -= m << 15 - f);
      }
    }
    if (c !== 0) throw new Error("[ReadHuffmanCodeLengths] space = " + c);
    for (; i < t; i++) n[i] = 0;
  }
  var Be = class {
    constructor(t, n) {
      this.alphabet_size = t, this.num_htrees = n, this.codes = new Array(n + n * wf[t + 31 >>> 5]), this.htrees = new Uint32Array(n);
    }
    decode(t) {
      let n = 0;
      for (let r = 0; r < this.num_htrees; r++) this.htrees[r] = n, n += et(this.alphabet_size, this.codes, n, t);
    }
  };
  function Gn([e, t]) {
    return { offset: e, nbits: t };
  }
  var bi = [[1, 2], [5, 2], [9, 2], [13, 2], [17, 3], [25, 3], [33, 3], [41, 3], [49, 4], [65, 4], [81, 4], [97, 4], [113, 5], [145, 5], [177, 5], [209, 5], [241, 6], [305, 6], [369, 7], [497, 8], [753, 9], [1265, 10], [2289, 11], [4337, 12], [8433, 13], [16625, 24]].map(Gn), Li = [[0, 0], [1, 0], [2, 0], [3, 0], [4, 0], [5, 0], [6, 1], [8, 1], [10, 2], [14, 2], [18, 3], [26, 3], [34, 4], [50, 4], [66, 5], [98, 5], [130, 6], [194, 7], [322, 8], [578, 9], [1090, 10], [2114, 12], [6210, 14], [22594, 24]].map(Gn), Ti = [[2, 0], [3, 0], [4, 0], [5, 0], [6, 0], [7, 0], [8, 0], [9, 0], [10, 1], [12, 1], [14, 2], [18, 2], [22, 3], [30, 3], [38, 4], [54, 4], [70, 5], [102, 5], [134, 6], [198, 7], [326, 8], [582, 9], [1094, 10], [2118, 24]].map(Gn), Ui = [0, 0, 8, 8, 0, 16, 8, 16, 16], Ci = [0, 8, 0, 8, 16, 0, 16, 8, 16];
  var zn = new Uint8Array([0, 0, 0, 0, 0, 0, 0, 0, 1, 1, 1, 1, 2, 2, 2, 2, 3, 3, 3, 3, 4, 4, 4, 4, 5, 5, 5, 5, 0, 0, 0, 0]), Hn = new Uint8Array([0, 0, 0, 0, 1, 1, 2, 2, 3, 3, 4, 4, 5, 5, 6, 6, 7, 7, 8, 8, 9, 9, 10, 10, 11, 11, 12, 12, 13, 13, 0, 0]);
  function Si(e, t) {
    let n = new Uint16Array(31);
    for (let i = 0; i < 31; i++) n[i] = t += 1 << e[i - 1];
    let r = new Int32Array(n[30]);
    for (let i = 1; i < 30; i++) for (let o = n[i]; o < n[i + 1]; ++o) r[o] = o - n[i] << 5 | i;
    return { base: n, rev: r };
  }
  var { base: Zn, rev: Bf } = Si(zn, 2);
  Zn[28] = 258;
  Bf[258] = 28;
  var { base: _i } = Si(Hn, 0), Wn = new Uint16Array(32768);
  for (let e = 0; e < 32768; e++) {
    let t = (e & 43690) >> 1 | (e & 21845) << 1;
    t = (t & 52428) >> 2 | (t & 13107) << 2, t = (t & 61680) >> 4 | (t & 3855) << 4, Wn[e] = ((t & 65280) >> 8 | (t & 255) << 8) >> 1;
  }
  function tt(e, t, n) {
    let r = new Uint16Array(t);
    for (let s = 0; s < e.length; s++) e[s] && ++r[e[s] - 1];
    let i = new Uint16Array(t);
    for (let s = 1; s < t; s++) i[s] = i[s - 1] + r[s - 1] << 1;
    let o;
    if (n) {
      o = new Uint16Array(1 << t);
      let s = 15 - t;
      for (let f = 0; f < e.length; f++) if (e[f]) {
        let c = f << 4 | e[f], a = t - e[f], u = i[e[f] - 1]++ << a;
        for (let l = u | (1 << a) - 1; u <= l; u++) o[Wn[u] >> s] = c;
      }
    } else {
      o = new Uint16Array(e.length);
      for (let s = 0; s < e.length; s++) e[s] && (o[s] = Wn[i[e[s] - 1]++] >> 15 - e[s]);
    }
    return o;
  }
  var gt = new Uint8Array(288);
  for (let e = 0; e < 144; e++) gt[e] = 8;
  for (let e = 144; e < 256; e++) gt[e] = 9;
  for (let e = 256; e < 280; e++) gt[e] = 7;
  for (let e = 280; e < 288; e++) gt[e] = 8;
  var Ri = new Uint8Array(32);
  for (let e = 0; e < 32; e++) Ri[e] = 5;
  var Ni = tt(gt, 9, 1), Oi = tt(Ri, 5, 1);
  function jt(e, t, n, r, i, o, s) {
    let f = n * 2, c = n, a = xe(t, n * 1080, s), u;
    a === 0 ? u = i[f + (o[c] & 1)] : a === 1 ? u = i[f + (o[c] - 1 & 1)] + 1 : u = a - 2, u >= e && (u -= e), r[n] = u, i[f + (o[c] & 1)] = u, o[c]++;
  }
  function Pi(e) {
    let t = { meta_block_length: 0, input_end: 0, is_uncompressed: 0, is_metadata: false };
    if (t.input_end = e.readBits(1), t.input_end && e.readBits(1)) return t;
    let n = e.readBits(2) + 4;
    if (n === 7) {
      if (t.is_metadata = true, e.readBits(1) !== 0) throw new Error("Invalid reserved bit");
      let r = e.readBits(2);
      if (r === 0) return t;
      for (let i = 0; i < r; i++) {
        let o = e.readBits(8);
        if (i + 1 === r && r > 1 && o === 0) throw new Error("Invalid size byte");
        t.meta_block_length |= o << i * 8;
      }
    } else for (let r = 0; r < n; r++) {
      let i = e.readBits(4);
      if (r + 1 === n && n > 4 && i === 0) throw new Error("Invalid size nibble");
      t.meta_block_length |= i << r * 4;
    }
    return t.meta_block_length++, !t.input_end && !t.is_metadata && (t.is_uncompressed = e.readBits(1)), t;
  }
  function Fi(e, t, n, r, i, o) {
    let s = i + 1, f = n & i, c = o.pos_ & Ee.IBUF_MASK;
    if (t < 8 || o.bit_pos_ + (t << 3) < o.bit_end_pos_) {
      for (; t-- > 0; ) o.readMoreInput(), r[f++] = o.readBits(8), f === s && (e.write(r, s), f = 0);
      return;
    }
    if (o.bit_end_pos_ < 32) throw new Error("copyUncompressedBlockToOutput: br.bit_end_pos_ < 32");
    for (; o.bit_pos_ < 32; ) r[f] = o.val_ >>> o.bit_pos_, o.bit_pos_ += 8, f++, t--;
    let a = o.bit_end_pos_ - o.bit_pos_ >> 3;
    if (c + a > Ee.IBUF_MASK) {
      let u = Ee.IBUF_MASK + 1 - c;
      for (let l = 0; l < u; l++) r[f + l] = o.buf_[c + l];
      a -= u, f += u, t -= u, c = 0;
    }
    for (let u = 0; u < a; u++) r[f + u] = o.buf_[c + u];
    if (f += a, t -= a, f >= s) {
      e.write(r, s), f -= s;
      for (let u = 0; u < f; u++) r[u] = r[s + u];
    }
    for (; f + t >= s; ) {
      if (a = s - f, o.input_.read(r, f, a) < a) throw new Error("copyUncompressedBlockToOutput: not enough bytes");
      e.write(r, s), t -= a, f = 0;
    }
    if (o.input_.read(r, f, t) < t) throw new Error("copyUncompressedBlockToOutput: not enough bytes");
    o.reset();
  }
  function Jt(e) {
    if (e.readBits(1)) {
      let t = e.readBits(3);
      return t === 0 ? 1 : e.readBits(t) + (1 << t);
    }
    return 0;
  }
  function Mi(e) {
    if (e.readBits(1) === 0) return 16;
    let t = e.readBits(3);
    return t > 0 ? 17 + t : (t = e.readBits(3), t > 0 ? 8 + t : 17);
  }
  function Di(e) {
    let t = e.bit_pos_ + 7 & -8;
    return !e.readBits(t - e.bit_pos_);
  }
  function mt(e, t, n) {
    let r = xe(e, t, n), { offset: i, nbits: o } = bi[r];
    return i + n.readBits(o);
  }
  var Kn = new Uint8Array([0, 0, 0, 0, 0, 0, 0, 0, 0, 4, 4, 0, 0, 4, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 8, 12, 16, 12, 12, 20, 12, 16, 24, 28, 12, 12, 32, 12, 36, 12, 44, 44, 44, 44, 44, 44, 44, 44, 44, 44, 32, 32, 24, 40, 28, 12, 12, 48, 52, 52, 52, 48, 52, 52, 52, 48, 52, 52, 52, 52, 52, 48, 52, 52, 52, 52, 52, 48, 52, 52, 52, 52, 52, 24, 12, 28, 12, 12, 12, 56, 60, 60, 60, 56, 60, 60, 60, 56, 60, 60, 60, 60, 60, 56, 60, 60, 60, 60, 60, 56, 60, 60, 60, 60, 60, 24, 12, 28, 12, 0, 0, 1, 0, 1, 0, 1, 0, 1, 0, 1, 0, 1, 0, 1, 0, 1, 0, 1, 0, 1, 0, 1, 0, 1, 0, 1, 0, 1, 0, 1, 0, 1, 0, 1, 0, 1, 0, 1, 0, 1, 0, 1, 0, 1, 0, 1, 0, 1, 0, 1, 0, 1, 0, 1, 0, 1, 0, 1, 0, 1, 0, 1, 0, 1, 2, 3, 2, 3, 2, 3, 2, 3, 2, 3, 2, 3, 2, 3, 2, 3, 2, 3, 2, 3, 2, 3, 2, 3, 2, 3, 2, 3, 2, 3, 2, 3, 2, 3, 2, 3, 2, 3, 2, 3, 2, 3, 2, 3, 2, 3, 2, 3, 2, 3, 2, 3, 2, 3, 2, 3, 2, 3, 2, 3, 2, 3, 2, 3, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 2, 2, 2, 2, 2, 2, 2, 2, 2, 2, 1, 1, 1, 1, 1, 1, 1, 2, 2, 2, 2, 2, 2, 2, 2, 2, 2, 2, 2, 2, 2, 2, 2, 2, 2, 2, 2, 2, 2, 2, 2, 2, 2, 1, 1, 1, 1, 1, 1, 3, 3, 3, 3, 3, 3, 3, 3, 3, 3, 3, 3, 3, 3, 3, 3, 3, 3, 3, 3, 3, 3, 3, 3, 3, 3, 1, 1, 1, 1, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 2, 2, 2, 2, 2, 2, 2, 2, 2, 2, 2, 2, 2, 2, 2, 2, 2, 2, 2, 2, 2, 2, 2, 2, 2, 2, 2, 2, 2, 2, 2, 2, 0, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 2, 2, 2, 2, 2, 2, 2, 2, 2, 2, 2, 2, 2, 2, 2, 2, 2, 2, 2, 2, 2, 2, 2, 2, 2, 2, 2, 2, 2, 2, 2, 2, 2, 2, 2, 2, 2, 2, 2, 2, 2, 2, 2, 2, 2, 2, 2, 2, 3, 3, 3, 3, 3, 3, 3, 3, 3, 3, 3, 3, 3, 3, 3, 3, 3, 3, 3, 3, 3, 3, 3, 3, 3, 3, 3, 3, 3, 3, 3, 3, 3, 3, 3, 3, 3, 3, 3, 3, 3, 3, 3, 3, 3, 3, 3, 3, 3, 3, 3, 3, 3, 3, 3, 3, 3, 3, 3, 3, 3, 3, 3, 3, 4, 4, 4, 4, 4, 4, 4, 4, 4, 4, 4, 4, 4, 4, 4, 4, 4, 4, 4, 4, 4, 4, 4, 4, 4, 4, 4, 4, 4, 4, 4, 4, 4, 4, 4, 4, 4, 4, 4, 4, 4, 4, 4, 4, 4, 4, 4, 4, 4, 4, 4, 4, 4, 4, 4, 4, 4, 4, 4, 4, 4, 4, 4, 4, 5, 5, 5, 5, 5, 5, 5, 5, 5, 5, 5, 5, 5, 5, 5, 5, 5, 5, 5, 5, 5, 5, 5, 5, 5, 5, 5, 5, 5, 5, 5, 5, 5, 5, 5, 5, 5, 5, 5, 5, 5, 5, 5, 5, 5, 5, 5, 5, 6, 6, 6, 6, 6, 6, 6, 6, 6, 6, 6, 6, 6, 6, 6, 7, 0, 8, 8, 8, 8, 8, 8, 8, 8, 8, 8, 8, 8, 8, 8, 8, 16, 16, 16, 16, 16, 16, 16, 16, 16, 16, 16, 16, 16, 16, 16, 16, 16, 16, 16, 16, 16, 16, 16, 16, 16, 16, 16, 16, 16, 16, 16, 16, 16, 16, 16, 16, 16, 16, 16, 16, 16, 16, 16, 16, 16, 16, 16, 16, 24, 24, 24, 24, 24, 24, 24, 24, 24, 24, 24, 24, 24, 24, 24, 24, 24, 24, 24, 24, 24, 24, 24, 24, 24, 24, 24, 24, 24, 24, 24, 24, 24, 24, 24, 24, 24, 24, 24, 24, 24, 24, 24, 24, 24, 24, 24, 24, 24, 24, 24, 24, 24, 24, 24, 24, 24, 24, 24, 24, 24, 24, 24, 24, 32, 32, 32, 32, 32, 32, 32, 32, 32, 32, 32, 32, 32, 32, 32, 32, 32, 32, 32, 32, 32, 32, 32, 32, 32, 32, 32, 32, 32, 32, 32, 32, 32, 32, 32, 32, 32, 32, 32, 32, 32, 32, 32, 32, 32, 32, 32, 32, 32, 32, 32, 32, 32, 32, 32, 32, 32, 32, 32, 32, 32, 32, 32, 32, 40, 40, 40, 40, 40, 40, 40, 40, 40, 40, 40, 40, 40, 40, 40, 40, 40, 40, 40, 40, 40, 40, 40, 40, 40, 40, 40, 40, 40, 40, 40, 40, 40, 40, 40, 40, 40, 40, 40, 40, 40, 40, 40, 40, 40, 40, 40, 40, 48, 48, 48, 48, 48, 48, 48, 48, 48, 48, 48, 48, 48, 48, 48, 56, 0, 1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 12, 13, 14, 15, 16, 17, 18, 19, 20, 21, 22, 23, 24, 25, 26, 27, 28, 29, 30, 31, 32, 33, 34, 35, 36, 37, 38, 39, 40, 41, 42, 43, 44, 45, 46, 47, 48, 49, 50, 51, 52, 53, 54, 55, 56, 57, 58, 59, 60, 61, 62, 63, 0, 1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 12, 13, 14, 15, 16, 17, 18, 19, 20, 21, 22, 23, 24, 25, 26, 27, 28, 29, 30, 31, 32, 33, 34, 35, 36, 37, 38, 39, 40, 41, 42, 43, 44, 45, 46, 47, 48, 49, 50, 51, 52, 53, 54, 55, 56, 57, 58, 59, 60, 61, 62, 63, 0, 1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 12, 13, 14, 15, 16, 17, 18, 19, 20, 21, 22, 23, 24, 25, 26, 27, 28, 29, 30, 31, 32, 33, 34, 35, 36, 37, 38, 39, 40, 41, 42, 43, 44, 45, 46, 47, 48, 49, 50, 51, 52, 53, 54, 55, 56, 57, 58, 59, 60, 61, 62, 63, 0, 1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 12, 13, 14, 15, 16, 17, 18, 19, 20, 21, 22, 23, 24, 25, 26, 27, 28, 29, 30, 31, 32, 33, 34, 35, 36, 37, 38, 39, 40, 41, 42, 43, 44, 45, 46, 47, 48, 49, 50, 51, 52, 53, 54, 55, 56, 57, 58, 59, 60, 61, 62, 63, 0, 0, 0, 0, 1, 1, 1, 1, 2, 2, 2, 2, 3, 3, 3, 3, 4, 4, 4, 4, 5, 5, 5, 5, 6, 6, 6, 6, 7, 7, 7, 7, 8, 8, 8, 8, 9, 9, 9, 9, 10, 10, 10, 10, 11, 11, 11, 11, 12, 12, 12, 12, 13, 13, 13, 13, 14, 14, 14, 14, 15, 15, 15, 15, 16, 16, 16, 16, 17, 17, 17, 17, 18, 18, 18, 18, 19, 19, 19, 19, 20, 20, 20, 20, 21, 21, 21, 21, 22, 22, 22, 22, 23, 23, 23, 23, 24, 24, 24, 24, 25, 25, 25, 25, 26, 26, 26, 26, 27, 27, 27, 27, 28, 28, 28, 28, 29, 29, 29, 29, 30, 30, 30, 30, 31, 31, 31, 31, 32, 32, 32, 32, 33, 33, 33, 33, 34, 34, 34, 34, 35, 35, 35, 35, 36, 36, 36, 36, 37, 37, 37, 37, 38, 38, 38, 38, 39, 39, 39, 39, 40, 40, 40, 40, 41, 41, 41, 41, 42, 42, 42, 42, 43, 43, 43, 43, 44, 44, 44, 44, 45, 45, 45, 45, 46, 46, 46, 46, 47, 47, 47, 47, 48, 48, 48, 48, 49, 49, 49, 49, 50, 50, 50, 50, 51, 51, 51, 51, 52, 52, 52, 52, 53, 53, 53, 53, 54, 54, 54, 54, 55, 55, 55, 55, 56, 56, 56, 56, 57, 57, 57, 57, 58, 58, 58, 58, 59, 59, 59, 59, 60, 60, 60, 60, 61, 61, 61, 61, 62, 62, 62, 62, 63, 63, 63, 63, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]), yt = new Uint16Array([1024, 1536, 1280, 1536, 0, 256, 768, 512]);
  function jn(e, t) {
    let n = 0;
    t.readMoreInput();
    let r = Jt(t) + 1, i = new Uint8Array(e);
    if (r <= 1) return [r, i];
    t.readBits(1) && (n = t.readBits(4) + 1);
    let s = [];
    for (let f = 0; f < 1080; f++) s[f] = new M(0, 0);
    et(r + n, s, 0, t);
    for (let f = 0; f < e; ) {
      t.readMoreInput();
      let c = xe(s, 0, t);
      if (c === 0) i[f] = 0, f++;
      else if (c <= n) {
        let a = 1 + (1 << c) + t.readBits(c);
        for (; --a; ) {
          if (f >= e) throw new Error("[DecodeContextMap] i >= context_map_size");
          i[f] = 0, f++;
        }
      } else i[f] = c - n, f++;
    }
    return t.readBits(1) && bf(i, e), [r, i];
  }
  function xf(e, t) {
    let n = e[t];
    for (let r = t; r; r--) e[r] = e[r - 1];
    e[0] = n;
  }
  function bf(e, t) {
    let n = new Uint8Array(256);
    for (let r = 0; r < 256; r++) n[r] = r;
    for (let r = 0; r < t; r++) {
      let i = e[r];
      e[r] = n[i], i && xf(n, i);
    }
  }
  var Xt = class {
    constructor(t) {
      this.buffer = t, this.pos = 0;
    }
    read(t, n, r) {
      this.pos + r > this.buffer.length && (r = this.buffer.length - this.pos);
      for (let i = 0; i < r; i++) t[n + i] = this.buffer[this.pos + i];
      return this.pos += r, r;
    }
  }, $t = class {
    constructor(t) {
      this.buffer = t, this.pos = 0;
    }
    write(t, n) {
      if (this.pos + n > this.buffer.length) throw new Error("brotli output buffer is not large enough");
      return this.buffer.set(t.subarray(0, n), this.pos), this.pos += n, n;
    }
  };
  var Lf = new Uint8Array([16, 17, 18, 0, 8, 7, 9, 6, 10, 5, 11, 4, 12, 3, 13, 2, 14, 1, 15]);
  function ce(e, t, n) {
    let r = t / 8 | 0;
    return (e[r] | e[r + 1] << 8) >> (t & 7) & n;
  }
  function Jn(e, t) {
    let n = t / 8 | 0;
    return (e[n] | e[n + 1] << 8 | e[n + 2] << 16) >> (t & 7);
  }
  function vi(e) {
    return (e + 7) / 8 | 0;
  }
  function Yi(e, t) {
    if (e[t] !== 31 || e[t + 1] !== 139 || e[t + 2] !== 8) return t;
    let n = e[t + 3];
    t += 10, n & 4 && (t += (e[t] | e[t + 1] << 8) + 2);
    for (let r = (n >> 3 & 1) + (n >> 4 & 1); r > 0; r -= +!e[t++]) ;
    return t + (n & 2);
  }
  function wt(e, t, n = 0, r = 0) {
    let i = t != null ? t : new Uint8Array(1024), o = e.length * 8;
    function s(f) {
      if (!t && f > i.length) {
        let c = i;
        i = new Uint8Array(Math.max(c.length * 2, f)), i.set(c);
      }
    }
    for (s(r); n < e.length; ) {
      let f = Yi(e, n), c = f > n;
      if (c && f >= e.length - 8) throw new Error("unexpected EOF");
      let a = f * 8, u = 0, l = 0, d = 0, A, p;
      do {
        if (!A) {
          u = ce(e, a, 1);
          let g = ce(e, a + 1, 3);
          if (a += 3, g) if (g === 1) A = Ni, p = Oi, l = 9, d = 5;
          else if (g === 2) {
            let I = ce(e, a, 31) + 257, x = ce(e, a + 10, 15) + 4, B = I + ce(e, a + 5, 31) + 1;
            a += 14;
            let w = new Uint8Array(B), b = new Uint8Array(19);
            for (let S = 0; S < x; ++S) b[Lf[S]] = ce(e, a + S * 3, 7);
            a += x * 3;
            let L = Math.max(...b), C = (1 << L) - 1, R = tt(b, L, 1);
            for (let S = 0; S < B; ) {
              let _ = R[ce(e, a, C)];
              a += _ & 15;
              let U = _ >> 4;
              if (U < 16) w[S++] = U;
              else {
                let F = 0, Y = 0;
                for (U === 16 ? (Y = 3 + ce(e, a, 3), a += 2, F = w[S - 1]) : U === 17 ? (Y = 3 + ce(e, a, 7), a += 3) : U === 18 && (Y = 11 + ce(e, a, 127), a += 7); Y--; ) w[S++] = F;
              }
            }
            let O = w.subarray(0, I), P = w.subarray(I);
            l = Math.max(...O), d = Math.max(...P), A = tt(O, l, 1), p = tt(P, d, 1);
          } else throw new Error("invalid block type");
          else {
            let I = vi(a) + 4, x = e[I - 4] | e[I - 3] << 8, B = I + x;
            if (B > e.length) throw new Error("unexpected EOF");
            s(r + x), i.set(e.subarray(I, B), r), r += x, a = B * 8;
            continue;
          }
          if (a > o) throw new Error("unexpected EOF");
        }
        let h = (1 << l) - 1, y = (1 << d) - 1;
        for (; ; ) {
          let g = A[Jn(e, a) & h], I = g >> 4;
          if (a += g & 15, a > o) throw new Error("unexpected EOF");
          if (!g) throw new Error("invalid length/literal");
          if (I < 256) r >= i.length && s(r + 1), i[r++] = I;
          else if (I === 256) {
            A = void 0;
            break;
          } else {
            let x = I - 254;
            if (I > 264) {
              let C = I - 257, R = zn[C];
              x = ce(e, a, (1 << R) - 1) + Zn[C], a += R;
            }
            if (!p) throw new Error("invalid distance map");
            let B = p[Jn(e, a) & y], w = B >> 4;
            if (!B) throw new Error("invalid distance");
            a += B & 15;
            let b = _i[w];
            if (w > 3) {
              let C = Hn[w];
              b += Jn(e, a) & (1 << C) - 1, a += C;
            }
            if (a > o) throw new Error("unexpected EOF");
            let L = r + x;
            if (r < b) throw new Error("unexpected dictionary case");
            for (s(L); r < L; r++) i[r] = i[r - b];
          }
        }
      } while (!u);
      if (!c) break;
      let m = vi(a) + 8;
      if (m > e.length) throw new Error("unexpected EOF");
      if (n = m, t && r >= i.length || Yi(e, n) === n) break;
    }
    return t ? i : i.subarray(0, r);
  }
  var Tf = `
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
XH/9kw/e+uTa937x6JlPn7j+86ee/PnpG7e/+yefvfzM7ddetBc/+977t3/83mcf/PknV4/fPvfq7e+/
+cm7P/z0/F/84uwzn7154uc/PvHp69//9I9/+Ml7P7r9/IXbz57/9Pqf3r7y5GdvX/vs+KlPn/7LT0+9
8en505+dP/PZ+eufPnP99jtvffripU+vnrz9J+duf/+GtefTZ37wyfU37JVPT7/+6bnXfv79lz678vTt
v3jV/v25Pc73HsfFP3j59ok3rc0BJ2xs7t08Zz7DAKYbJnK5UgK2jQzJmCC4augYsG4CCZp91RPMCbYW
8rY2w92psSU9JsJr5eZ15HTJPhdaiJXaqRIg7wbBWKEHHX5adwdhvA2PhJOVkIQAXgHUR5kUgqH6MGbJ
Tde53MIZEy6yqT3ANRAzmtC71THhd+I63zxX1ps3X4Z9ESjZchjwqiFzLkBagm7Pm5oZd/Ona2Dpo0SW
Y7IEIhOZVrcgTg4z9eUeatU7/9w2XQdQNR4xq0vb/pGqKBvnbA8aB2VF1VrreWvMzZdXR+KVEBjpfVg7
ksxeQS+zV7Fw2NR4Ckd5E65GGF/Zc94LlRfsBWghULUSXnoJFac+6hn2H7HmV49EANm8/B5nSxkwvsbN
MkyBIZCVfSDxXmYmA5BcYsTQZk6SrdK/FWjBJmCS0fODJopqn2RJ7A+85DaKjp9kYWwVBb/Kf1/lu5f5
1gV+7ImoRK4i5Sf+9vSf+1v4/Bv89zVW7L4W11FV8mv88HNxneNshm76GptxJr5+ultDqWKw2ngJcDTp
wt++epL1y8/wM+f5+2n+/jN+/QKLo1/li6ejSRejbLnu/njc4kJUDb8Sb1lLXuArF3k7Nen5uJeKlL/B
eurHvan45Ud8imd4R/XYxahQ/gILnD8Vdcpf4/9Oq846r6BOuBL1zk/xuz/gTc/FXX4Q5d7Vkxeyeu0a
uKeiSDwHzvvZOuqElznHWy95b+MBv8NC7M9HJ5yKe/0gCrefZm+kausvRUed5IfVnu/FTc9Hj6nlN2LQ
7c+no0r9j+Je34su0gVVEv4Dvqjevsi+0nx4IwZaj6O5eiN69Tg74Q027wxbq68/EQ17HK97XXnNZ81V
jc5TbO25KGN/IZ7iRZ8q3s/n/bnw7ln++2I84Ktxr+Ns/7Woaq9G/jj+1IdP8JG1gk7zxTRbTkfzXmOb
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
+y++LtIcOB5PrcLur8W9XuSTnkS9eG//1agFf7V95DRv/Qrsf3z+xayvLscKusrLnon+POMF7ts2q69+
GCXUL7bP5b16nO15Ij7P5uHKp9nmC+zJk+yli+3Y+Tq6EaXkH8/2jcvx+pl2DqvfMMfeiK9ci8/rM1dj
nV5j807zk5pvmv8vRZ+cjkG5EnNAbb7iDda4t3M19eETsd6f5NWuRJ+8lu0Px7NnzPYcf6LoUtw3tecC
q9WnfYb3xdXOZ/Mnzc/jMUsv8y0WsvfxeiGbY6dizrzKm6a1prXwwvT+eZzf0lo7z2f/IK6j+a9N/vnp
Pf9afOa1bM5oYl/M9oGfRZ+8ETv5ad+j8JXz0bAf8InS9S/ECnqv7Qe89Xi8dTZG/EyMAluibmnX+wtT
e0U7uLHWfJ5f9odN+4P/qbHQ3HuG1+e08V36QnvG+fOmfj7FP6/yM29EI5/zZ/TPXI0Bupg94xPx7wu8
wmW+/k52Vl7w72Lf0Hn3ahp3qkVDF/tpKiS/TT3pR5Pq86Vb74Ri88cnoC798Sm+foWKyK1Ws5SUT926
SDXvpAOeFJZfzzSW37QrvAldcOhphzI4Xp3SEH9Myti438cn/V7hAVNVmrrXev0NtMnVpi+46jh+P4fP
+jXPfXySV1J73qLudVzzdXvvFBSp7TpX/fNQ6H6cn4K+9ROhUU4V6VeSNvlbt37Cp4DW+Jnsvk9Sn5tt
c4VzKVJfomq3FL+hzX0Kz88+DWXst6hv/rj0xqVdTR3xS9Sf1uuPUsX8rPfb43zKM1KsvnUWz4/r8NUr
1Et/mq9Dxfws+iB9lxrdrtd9ht94068v3XK1B9d+x5/xvM2Dp29d4hXfSnrdP8v+vUwFbe/zVuvcZkbb
J+ehh+7j/oara7fa8U/E62lMoe99DXMvxiKe8dZraI36wa7qiuPWX49TuTzUvWNcMPPe8vnzpv32JK+M
+X/d/oJO+mW2IObGGSq+n/W2XcXrjCsi8ge3vS0nisj/3gxmJm1wx55SUmN9PPToZb99h3LTEVam+DDY
eIPN2R1MhkivZQIUDyJ7KqK1Wg9Xx5secZzPscE5Jr9Z+hwSs81tZ2JWwHlAB8Fztq2eUu1y1p1U5D20
NMlAP4KSuvP2TyeERIdKtYd8IsJh9yO/s7oxhuyJyBae+d3L5F9kZhhkjzDs1hBlrT2hkWEgvrgWIHQy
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`, en;
  function Qi() {
    if (!en) {
      en = new Uint8Array(122784);
      let e = atob(Tf), t = new Uint8Array(e.length);
      for (let n = 0; n < e.length; n++) t[n] = e.charCodeAt(n);
      wt(t, en);
    }
    return en;
  }
  var T = 0, ki = 1, Uf = 2, Cf = 3, Sf = 4, _f = 5, Rf = 6, Nf = 7, Of = 8, Vi = 9, V = 10, W = 11, Xn = 12, Pf = 13, Ff = 14, Mf = 15, Df = 16, vf = 17, Yf = 18, Qf = 20, E = class {
    constructor(t, n, r) {
      this.prefix = new Uint8Array(t.length), this.transform = n, this.suffix = new Uint8Array(r.length);
      for (let i = 0; i < t.length; i++) this.prefix[i] = t.charCodeAt(i);
      for (let i = 0; i < r.length; i++) this.suffix[i] = r.charCodeAt(i);
    }
  }, tn = [new E("", T, ""), new E("", T, " "), new E(" ", T, " "), new E("", Xn, ""), new E("", V, " "), new E("", T, " the "), new E(" ", T, ""), new E("s ", T, " "), new E("", T, " of "), new E("", V, ""), new E("", T, " and "), new E("", Pf, ""), new E("", ki, ""), new E(", ", T, " "), new E("", T, ", "), new E(" ", V, " "), new E("", T, " in "), new E("", T, " to "), new E("e ", T, " "), new E("", T, '"'), new E("", T, "."), new E("", T, '">'), new E("", T, `
`), new E("", Cf, ""), new E("", T, "]"), new E("", T, " for "), new E("", Ff, ""), new E("", Uf, ""), new E("", T, " a "), new E("", T, " that "), new E(" ", V, ""), new E("", T, ". "), new E(".", T, ""), new E(" ", T, ", "), new E("", Mf, ""), new E("", T, " with "), new E("", T, "'"), new E("", T, " from "), new E("", T, " by "), new E("", Df, ""), new E("", vf, ""), new E(" the ", T, ""), new E("", Sf, ""), new E("", T, ". The "), new E("", W, ""), new E("", T, " on "), new E("", T, " as "), new E("", T, " is "), new E("", Nf, ""), new E("", ki, "ing "), new E("", T, `
	`), new E("", T, ":"), new E(" ", T, ". "), new E("", T, "ed "), new E("", Qf, ""), new E("", Yf, ""), new E("", Rf, ""), new E("", T, "("), new E("", V, ", "), new E("", Of, ""), new E("", T, " at "), new E("", T, "ly "), new E(" the ", T, " of "), new E("", _f, ""), new E("", Vi, ""), new E(" ", V, ", "), new E("", V, '"'), new E(".", T, "("), new E("", W, " "), new E("", V, '">'), new E("", T, '="'), new E(" ", T, "."), new E(".com/", T, ""), new E(" the ", T, " of the "), new E("", V, "'"), new E("", T, ". This "), new E("", T, ","), new E(".", T, " "), new E("", V, "("), new E("", V, "."), new E("", T, " not "), new E(" ", T, '="'), new E("", T, "er "), new E(" ", W, " "), new E("", T, "al "), new E(" ", W, ""), new E("", T, "='"), new E("", W, '"'), new E("", V, ". "), new E(" ", T, "("), new E("", T, "ful "), new E(" ", V, ". "), new E("", T, "ive "), new E("", T, "less "), new E("", W, "'"), new E("", T, "est "), new E(" ", V, "."), new E("", W, '">'), new E(" ", T, "='"), new E("", V, ","), new E("", T, "ize "), new E("", W, "."), new E("\xC2\xA0", T, ""), new E(" ", T, ","), new E("", V, '="'), new E("", W, '="'), new E("", T, "ous "), new E("", W, ", "), new E("", V, "='"), new E(" ", V, ","), new E(" ", W, '="'), new E(" ", W, ", "), new E("", W, ","), new E("", W, "("), new E("", W, ". "), new E(" ", W, "."), new E("", W, "='"), new E(" ", W, ". "), new E(" ", V, '="'), new E(" ", W, "='"), new E(" ", V, "='")], Gi = tn.length;
  function qi(e, t) {
    return e[t] < 192 ? (e[t] >= 97 && e[t] <= 122 && (e[t] ^= 32), 1) : e[t] < 224 ? (e[t + 1] ^= 32, 2) : (e[t + 2] ^= 5, 3);
  }
  function Wi(e, t, n, r, i) {
    let o = Qi(), { prefix: s } = tn[i], { suffix: f } = tn[i], c = tn[i].transform, a = c < Xn ? 0 : c - (Xn - 1), u = t;
    a > r && (a = r);
    let l = 0;
    for (; l < s.length; ) e[t++] = s[l++];
    n += a, r -= a, c <= Vi && (r -= c);
    for (let p = 0; p < r; p++) e[t++] = o[n + p];
    let d = t - r;
    if (c === V) qi(e, d);
    else if (c === W) for (; r > 0; ) {
      let p = qi(e, d);
      d += p, r -= p;
    }
    let A = 0;
    for (; A < f.length; ) e[t++] = f[A++];
    return t - u;
  }
  var kf = 256, qf = 704, Vf = 26, zi = 6, Hi = 2, $n = 16, Gf = new Uint8Array([3, 2, 1, 0, 3, 3, 3, 3, 3, 3, 2, 2, 2, 2, 2, 2]), Wf = new Int8Array([0, 0, 0, 0, -1, 1, -2, 2, -3, 3, -1, 1, -2, 2, -3, 3]), zf = new Uint32Array([0, 0, 0, 0, 0, 4096, 9216, 21504, 35840, 44032, 53248, 63488, 74752, 87040, 93696, 100864, 104704, 106752, 108928, 113536, 115968, 118528, 119872, 121280, 122016]), Hf = new Uint8Array([0, 0, 0, 0, 10, 10, 11, 11, 10, 10, 10, 10, 10, 9, 9, 8, 7, 7, 8, 7, 7, 6, 6, 5, 5]), Zf = 4, Zi = 24;
  function er(e, t) {
    let n = new Uint8Array(t), r = new Xt(e), i = new $t(n);
    return Kf(r, i), n;
  }
  function Kf(e, t) {
    let n = 0, r = 0, i = 0, o = [16, 15, 11, 4], s = 0, f = [new Be(0, 0), new Be(0, 0), new Be(0, 0)], c = 128 + Ee.READ_SIZE, a = new Ee(e), u = Mi(a), l = (1 << u) - 16, d = 1 << u, A = d - 1, p = new Uint8Array(d + c + Zi), m = d, h = [], y = [];
    for (let g = 0; g < 3 * 1080; g++) h[g] = new M(0, 0), y[g] = new M(0, 0);
    for (; !r; ) {
      let g = [268435456, 268435456, 268435456], I = [0], x = [1, 1, 1], B = [0, 1, 0, 1, 0, 1], w = [0];
      for (let N = 0; N < 3; N++) f[N].codes = [], f[N].htrees = new Uint32Array();
      a.readMoreInput();
      let b = Pi(a), L = b.meta_block_length;
      if (n + L > t.buffer.length) {
        let N = new Uint8Array(n + L);
        N.set(t.buffer), t.buffer = N;
      }
      if (r = b.input_end, b.is_metadata) {
        for (Di(a); L > 0; --L) a.readMoreInput(), a.readBits(8);
        continue;
      }
      if (L === 0) continue;
      if (b.is_uncompressed) {
        a.bit_pos_ = a.bit_pos_ + 7 & -8, Fi(t, L, n, p, A, a), n += L;
        continue;
      }
      for (let N = 0; N < 3; N++) x[N] = Jt(a) + 1, x[N] >= 2 && (et(x[N] + 2, h, N * 1080, a), et(Vf, y, N * 1080, a), g[N] = mt(y, N * 1080, a), w[N] = 1);
      a.readMoreInput();
      let C = a.readBits(2), R = $n + (a.readBits(4) << C), O = (1 << C) - 1, P = R + (48 << C), S = new Uint8Array(x[0]);
      for (let N = 0; N < x[0]; N++) a.readMoreInput(), S[N] = a.readBits(2) << 1;
      let [_, U] = jn(x[0] << zi, a), [F, Y] = jn(x[2] << Hi, a);
      f[0] = new Be(kf, _), f[1] = new Be(qf, x[1]), f[2] = new Be(P, F);
      for (let N = 0; N < 3; ++N) f[N].decode(a);
      let H = 0, D = 0, k = S[I[0]], fe = yt[k], te = yt[k + 1], le = f[1].htrees[0];
      for (; L > 0; ) {
        let N;
        a.readMoreInput(), g[1] === 0 && (jt(x[1], h, 1, I, B, w, a), g[1] = mt(y, 1080, a), le = f[1].htrees[I[1]]), g[1]--;
        let J = xe(f[1].codes, le, a), ee = J >> 6;
        ee >= 2 ? (ee -= 2, N = -1) : N = 0;
        let X = Ui[ee] + (J >> 3 & 7), ne = Li[X], v = ne.offset + a.readBits(ne.nbits), K = Ci[ee] + (J & 7), $ = Ti[K], Q = $.offset + a.readBits($.nbits), ae = p[n - 1 & A], Oe = p[n - 2 & A];
        for (let re = 0; re < v; re++) {
          a.readMoreInput(), g[0] === 0 && (jt(x[0], h, 0, I, B, w, a), g[0] = mt(y, 0, a), H = I[0] << zi, k = S[I[0]], fe = yt[k], te = yt[k + 1]);
          let he = Kn[fe + ae] | Kn[te + Oe], ge = U[H + he];
          g[0]--, Oe = ae, ae = xe(f[0].codes, f[0].htrees[ge], a), p[n & A] = ae, (n & A) === A && t.write(p, d), n++;
        }
        if (L -= v, L <= 0) break;
        if (N < 0) {
          a.readMoreInput(), g[2] === 0 && (jt(x[2], h, 2, I, B, w, a), g[2] = mt(y, 2 * 1080, a), D = I[2] << Hi), g[2]--;
          let re = (Q > 4 ? 3 : Q - 2) & 255, he = Y[D + re];
          if (N = xe(f[2].codes, f[2].htrees[he], a), N >= R) {
            N -= R;
            let ge = N & O;
            N >>= C;
            let Le = (N >> 1) + 1, me = (2 + (N & 1) << Le) - 4;
            N = R + (me + a.readBits(Le) << C) + ge;
          }
        }
        let ue = jf(N, o, s);
        if (ue < 0) throw new Error("[BrotliDecompress] invalid distance");
        n < l && i !== l ? i = n : i = l;
        let Pe = n & A;
        if (ue > i) if (Q >= Zf && Q <= Zi) {
          let re = zf[Q], he = ue - i - 1, ge = Hf[Q], Le = (1 << ge) - 1, me = he & Le, Er = he >> ge;
          if (re += me * Q, Er < Gi) {
            let An = Wi(p, Pe, re, Q, Er);
            if (Pe += An, n += An, L -= An, Pe >= m) {
              t.write(p, d);
              for (let Tt = 0; Tt < Pe - m; Tt++) p[Tt] = p[m + Tt];
            }
          } else throw new Error("Invalid backward reference");
        } else throw new Error("Invalid backward reference");
        else {
          if (N > 0 && (o[s & 3] = ue, s++), Q > L) throw new Error("Invalid backward reference");
          for (let re = 0; re < Q; re++) p[n & A] = p[n - ue & A], (n & A) === A && t.write(p, d), n++, L--;
        }
      }
      n &= 1073741823;
    }
    t.write(p, n & A);
  }
  function jf(e, t, n) {
    return e < $n ? (n += Gf[e], n &= 3, t[n] + Wf[e]) : e - $n + 1;
  }
  function nr(e, t) {
    let n = new Uint8Array(t);
    try {
      let r = 0, i = 0;
      for (; r < e.length - 8; ) {
        let o = e[r++] << 24 | e[r++] << 16 | e[r++] << 8 | e[r++], s = e[r++] << 24 | e[r++] << 16 | e[r++] << 8 | e[r++];
        if (e.length - r < s) throw new Error("lz4 not hadoop");
        if (n.length < o) throw new Error("lz4 not hadoop");
        if (tr(e.subarray(r, r + s), n, i) !== o) throw new Error("lz4 not hadoop");
        if (r += s, i += o, r === e.length) return n;
      }
      if (r < e.length) throw new Error("lz4 not hadoop");
    } catch (r) {
      if (r instanceof Error && r.message !== "lz4 not hadoop") throw r;
      tr(e, n, 0);
    }
    return n;
  }
  function rr(e, t) {
    let n = new Uint8Array(t);
    return tr(e, n, 0), n;
  }
  function tr(e, t, n) {
    let r = n;
    for (let i = 0; i < e.length; ) {
      let o = e[i++], s = o >> 4;
      if (s) {
        let d = s + 240;
        for (; d === 255; ) s += d = e[i++];
        t.set(e.subarray(i, i + s), r), r += s, i += s;
      }
      if (i >= e.length) return r - n;
      let f = e[i++] | e[i++] << 8;
      if (!f || f > r) throw new Error(`lz4 offset out of range ${f}`);
      let c = o & 15, a = c + 240;
      for (; a === 255; ) c += a = e[i++];
      c += 4;
      let u = r - f, l = r + c;
      for (; r < l; ) t[r++] = t[u++];
    }
    return r - n;
  }
  var ir = { SNAPPY: Vn(), GZIP: (e, t) => wt(e, new Uint8Array(t)), BROTLI: er, ZSTD: (e) => wi(e), LZ4: nr, LZ4_RAW: rr };
  var z = class {
    constructor(t = 1024) {
      this.buffer = new ArrayBuffer(t), this.view = new DataView(this.buffer), this.offset = 0, this.index = 0;
    }
    ensure(t) {
      if (this.index + t > this.buffer.byteLength) {
        let n = Math.max(this.buffer.byteLength * 2, this.index + t), r = new ArrayBuffer(n);
        new Uint8Array(r).set(new Uint8Array(this.buffer)), this.buffer = r, this.view = new DataView(this.buffer);
      }
    }
    finish() {
    }
    getBuffer() {
      return this.buffer.slice(0, this.index);
    }
    getBytes() {
      return new Uint8Array(this.buffer, 0, this.index);
    }
    appendUint8(t) {
      this.ensure(1), this.view.setUint8(this.index, t), this.offset++, this.index++;
    }
    appendUint32(t) {
      this.ensure(4), this.view.setUint32(this.index, t, true), this.offset += 4, this.index += 4;
    }
    appendInt32(t) {
      this.ensure(4), this.view.setInt32(this.index, t, true), this.offset += 4, this.index += 4;
    }
    appendInt64(t) {
      this.ensure(8), this.view.setBigInt64(this.index, BigInt(t), true), this.offset += 8, this.index += 8;
    }
    appendFloat32(t) {
      this.ensure(4), this.view.setFloat32(this.index, t, true), this.offset += 4, this.index += 4;
    }
    appendFloat64(t) {
      this.ensure(8), this.view.setFloat64(this.index, t, true), this.offset += 8, this.index += 8;
    }
    appendBuffer(t) {
      this.appendBytes(new Uint8Array(t));
    }
    appendBytes(t) {
      this.ensure(t.length), new Uint8Array(this.buffer, this.index, t.length).set(t), this.offset += t.length, this.index += t.length;
    }
    appendVarInt(t) {
      for (; ; ) if ((t & -128) === 0) {
        this.appendUint8(t);
        return;
      } else this.appendUint8(t & 127 | 128), t >>>= 7;
    }
    appendVarBigInt(t) {
      for (; ; ) if ((t & ~/* @__PURE__ */ BigInt("0x7f")) === /* @__PURE__ */ BigInt("0")) {
        this.appendUint8(Number(t));
        return;
      } else this.appendUint8(Number(t & /* @__PURE__ */ BigInt("0x7f") | /* @__PURE__ */ BigInt("0x80"))), t >>= /* @__PURE__ */ BigInt("7");
    }
    appendZigZag(t) {
      typeof t == "number" ? this.appendVarInt(t << 1 ^ t >> 31) : this.appendVarBigInt(t << /* @__PURE__ */ BigInt("1") ^ t >> /* @__PURE__ */ BigInt("63"));
    }
  };
  var nt = class {
    constructor(t) {
      this.fields = t;
    }
  };
  function be(e, t) {
    or(e, 12, t);
  }
  function or(e, t, n) {
    if (t !== 1 && t !== 2) if (t === 3 && typeof n == "number") e.appendUint8(n);
    else if (t === 5 && typeof n == "number") e.appendZigZag(n);
    else if (t === 6 && typeof n == "bigint") e.appendZigZag(n);
    else if (t === 7 && typeof n == "number") e.appendFloat64(n);
    else if (t === 8 && typeof n == "string") {
      let r = new TextEncoder().encode(n);
      e.appendVarInt(r.length), e.appendBytes(r);
    } else if (t === 8 && n instanceof Uint8Array) e.appendVarInt(n.byteLength), e.appendBytes(n);
    else if (t === 9 && Array.isArray(n)) {
      let r = Jf(n);
      if (n.length > 14 ? (e.appendUint8(240 | r), e.appendVarInt(n.length)) : e.appendUint8(n.length << 4 | r), r === 2) for (let i of n) e.appendUint8(i ? 1 : 0);
      else for (let i of n) or(e, r, i);
    } else if (t === 12 && n instanceof nt) {
      let r = 0;
      for (let [i, o, s] of n.fields) s !== void 0 && (r = Ki(e, r, i, o, s));
      e.appendUint8(0);
    } else if (t === 12 && typeof n == "object") {
      let r = 0;
      for (let [i, o] of Object.entries(n)) {
        if (o === void 0) continue;
        let s = parseInt(i.replace(/^field_/, ""), 10);
        if (Number.isNaN(s)) throw new Error(`thrift invalid field name: ${i}. Expected "field_###"`);
        let f = ji(o);
        r = Ki(e, r, s, f, o);
      }
      e.appendUint8(0);
    } else throw new Error(`thrift invalid type ${t} for value ${n}`);
  }
  function Ki(e, t, n, r, i) {
    let o = n - t;
    if (o <= 0) throw new Error(`thrift non-monotonic field id: fid=${n}, lastFid=${t}`);
    return o > 15 ? (e.appendUint8(r), e.appendZigZag(n)) : e.appendUint8(o << 4 | r), or(e, r, i), n;
  }
  function ji(e) {
    if (e === true) return 1;
    if (e === false) return 2;
    if (Number.isInteger(e)) return 5;
    if (typeof e == "number") return 7;
    if (typeof e == "bigint") return 6;
    if (typeof e == "string" || e instanceof Uint8Array) return 8;
    if (Array.isArray(e)) return 9;
    if (e && typeof e == "object") return 12;
    throw new Error(`Cannot determine thrift compact type for: ${e}`);
  }
  function Jf(e) {
    let t = 0;
    for (let n of e) {
      let r = ji(n);
      if (r === 1 && (r = 2), t || (t = r), t === 7 && r === 5 && (r = 7), t === 5 && r === 7 && (t = 7), r !== t) throw new Error(`thrift invalid type for list element: ${n} (expected type ${t})`);
    }
    return t != null ? t : 3;
  }
  var Xf = new Uint32Array([1203114875, 1150766481, 2284105051, 2729912477, 1884591559, 770785867, 2667333959, 1550580529]), Xi = 32, Ji = 128 * 1024 * 1024;
  function $f(e, t) {
    return Number((e >> /* @__PURE__ */ BigInt("32")) * BigInt(t) >> /* @__PURE__ */ BigInt("32"));
  }
  function ea(e) {
    let t = new Uint32Array(8), n = Number(e & /* @__PURE__ */ BigInt("0xffffffff")) | 0;
    for (let r = 0; r < 8; r++) t[r] = 1 << (Math.imul(n, Xf[r]) >>> 27);
    return t;
  }
  function ta(e, t) {
    let n = $f(t, e.length >> 3) << 3, r = ea(t);
    for (let i = 0; i < 8; i++) e[n + i] |= r[i];
  }
  function na(e) {
    let t = 1;
    for (; t < e; ) t <<= 1;
    return t;
  }
  function ra(e, t) {
    if (!(t > 0 && t < 1)) throw new Error(`bloom filter fpp must be in (0, 1), got ${t}`);
    if (!(e >= 0)) throw new Error(`bloom filter ndv must be >= 0, got ${e}`);
    let n = -8 * e / Math.log(1 - t ** (1 / 8)), r = Math.ceil(n / 8);
    return r <= Ji ? na(Math.max(r, Xi)) : Ji;
  }
  var nn = class {
    constructor(t, { fpp: n = 0.01, maxBytes: r = 1024 * 1024 } = {}) {
      this.element = t, this.fpp = n, this.maxBytes = r, this.hashes = /* @__PURE__ */ new Set(), this.skipped = 0;
    }
    insert(t) {
      if (t == null) return;
      let n = ct(t, this.element);
      if (n === void 0) {
        this.skipped++;
        return;
      }
      this.hashes.add(n);
    }
    finalize() {
      if (this.skipped > 0 || this.hashes.size === 0) return;
      let t = ra(this.hashes.size, this.fpp);
      for (; t > this.maxBytes && t > Xi; ) t >>= 1;
      if (t > this.maxBytes) return;
      let n = new Uint32Array(t >> 2);
      for (let r of this.hashes) ta(n, r);
      return n;
    }
  };
  function ia(e, t) {
    if (t.length % 8 !== 0) throw new Error(`bloom filter block count must be a multiple of 8 uint32 words, got ${t.length}`);
    be(e, { field_1: t.byteLength, field_2: { field_1: {} }, field_3: { field_1: {} }, field_4: { field_1: {} } });
    for (let n = 0; n < t.length; n++) e.appendUint32(t[n]);
  }
  function $i(e, t) {
    for (let { chunk: n, bloomFilter: r } of t) {
      if (!r || !n.meta_data) continue;
      let i = e.offset;
      ia(e, r), n.meta_data.bloom_filter_offset = BigInt(i), n.meta_data.bloom_filter_length = e.offset - i;
    }
  }
  var to = 10, It = 1 << to, oa = 256, sa = 32, fa = 8, aa = 5, sr = [1, 10, 100, 1e3, 1e4, 1e5, 1e6, 1e7, 1e8, 1e9, 1e10, 1e11, 1e12, 1e13, 1e14, 1e15, 1e16, 1e17, 1e18], fr = [1, 0.1, 0.01, 1e-3, 1e-4, 1e-5, 1e-6, 1e-7, 1e-8, 1e-9, 1e-10, 1e-11, 1e-12, 1e-13, 1e-14, 1e-15, 1e-16, 1e-17, 1e-18], ca = sr.slice(0, 11).map(Math.fround), la = fr.slice(0, 11).map(Math.fround), rn = 2 ** 32, eo = 2 ** 63;
  function no(e, t, n) {
    let r;
    if (n === "FLOAT") r = t instanceof Float32Array ? t : Float32Array.from(t);
    else if (n === "DOUBLE") r = t instanceof Float64Array ? t : Float64Array.from(t);
    else throw new Error(`ALP encoding unsupported type: ${n}`);
    let i = Math.ceil(r.length / It), o = da(r, i), s = [];
    for (let c = 0; c < i; c++) {
      let a = new z();
      ua(a, r.subarray(c * It, (c + 1) * It), o), s.push(a.getBytes());
    }
    e.appendUint8(0), e.appendUint8(0), e.appendUint8(to), e.appendInt32(r.length);
    let f = i * 4;
    for (let c of s) e.appendUint32(f), f += c.length;
    for (let c of s) e.appendBytes(c);
  }
  function ua(e, t, n) {
    let r = t instanceof Float32Array, [i, o] = n.length === 1 ? n[0] : io(t, n, oa), s = new Float64Array(t.length), f = [], c;
    for (let p = 0; p < t.length; p++) {
      let m = ro(t[p], i, o, r);
      m === void 0 ? f.push(p) : (s[p] = m, c != null ? c : c = m);
    }
    for (let p of f) s[p] = c != null ? c : 0;
    let a = 1 / 0, u = -1 / 0;
    for (let p of s) p < a && (a = p), p > u && (u = p);
    let l = Math.min(ar(u - a), 64);
    e.appendUint8(i), e.appendUint8(o), e.appendUint8(f.length & 255), e.appendUint8(f.length >> 8), r ? e.appendInt32(a) : e.appendInt64(BigInt(a)), e.appendUint8(l), pa(e, s, a, l);
    for (let p of f) e.appendUint8(p & 255), e.appendUint8(p >> 8);
    let d = t.BYTES_PER_ELEMENT, A = new Uint8Array(t.buffer, t.byteOffset, t.byteLength);
    for (let p of f) e.appendBytes(A.subarray(p * d, (p + 1) * d));
  }
  function ro(e, t, n, r) {
    if (!Number.isFinite(e) || Object.is(e, -0)) return;
    let i = Math.round(e * sr[t] * fr[n]);
    if (r) {
      if (i < -2147483648 || i > 2147483647) return;
      if (Math.fround(Math.fround(Math.fround(i) * ca[n]) * la[t]) === e) return i;
    } else {
      if (i < -eo || i >= eo) return;
      if (i * sr[n] * fr[t] === e) return i;
    }
  }
  function da(e, t) {
    var _a3;
    let n = e instanceof Float32Array ? 10 : 18, r = [];
    for (let s = 0; s <= n; s++) for (let f = 0; f <= s; f++) r.push([s, f]);
    let i = /* @__PURE__ */ new Map(), o = Math.min(fa, t);
    for (let s = 0; s < o; s++) {
      let f = Math.floor(s * t / o), c = io(e.subarray(f * It, (f + 1) * It), r, sa);
      i.set(c, ((_a3 = i.get(c)) != null ? _a3 : 0) + 1);
    }
    return [...i.entries()].sort((s, f) => f[1] - s[1]).slice(0, aa).map(([s]) => s);
  }
  function io(e, t, n) {
    let r = e instanceof Float32Array, i = Math.min(n, e.length), o = e.length / i, s = (2 + e.BYTES_PER_ELEMENT) * 8, f = t[0], c = 1 / 0;
    for (let a of t) {
      let [u, l] = a, d = 0, A = 1 / 0, p = -1 / 0;
      for (let y = 0; y < i; y++) {
        let g = ro(e[Math.floor(y * o)], u, l, r);
        g === void 0 ? d++ : (g < A && (A = g), g > p && (p = g));
      }
      let m = p > A ? ar(p - A) : 0, h = i * m + d * s;
      h < c && (c = h, f = a);
    }
    return f;
  }
  function ar(e) {
    return e < rn ? 32 - Math.clz32(e) : 32 + ar(Math.floor(e / rn));
  }
  function pa(e, t, n, r) {
    if (!r) return;
    let i = 0, o = 0;
    function s(a, u) {
      for (; u > 0; ) {
        let l = Math.min(8 - o, u);
        i |= (a & (1 << l) - 1) << o, a >>>= l, o += l, u -= l, o === 8 && (e.appendUint8(i), i = 0, o = 0);
      }
    }
    let f = Math.min(r, 32), c = r - f;
    for (let a of t) {
      let u = a - n;
      if (Number.isSafeInteger(u)) s(u % rn, f), c && s(Math.floor(u / rn), c);
      else {
        let l = BigInt(a) - BigInt(n);
        s(Number(l & /* @__PURE__ */ BigInt("0xffffffff")), f), s(Number(l >> /* @__PURE__ */ BigInt("32")), c);
      }
    }
    o && e.appendUint8(i);
  }
  function Ye(e, t, n) {
    if (t.length === 0) {
      e.appendVarInt(128), e.appendVarInt(4), e.appendVarInt(0), e.appendVarInt(0);
      return;
    }
    if (typeof t[0] != "number" && typeof t[0] != "bigint") throw new Error("deltaBinaryPack only supports number or bigint arrays");
    Aa(t) ? ha(e, t, n === "INT32") : ga(e, t, n === "INT32" ? 32 : 64);
  }
  function Aa(e) {
    if (e instanceof Int32Array) return true;
    for (let t = 0; t < e.length; t++) {
      let n = e[t];
      if (typeof n != "number" || n !== (n | 0)) return false;
    }
    return true;
  }
  function ha(e, t, n) {
    var _a3;
    let r = t.length;
    e.appendVarInt(128), e.appendVarInt(4), e.appendVarInt(r), cr(e, t[0]);
    let i = [], o = new Float64Array(128), s = new Uint8Array(4), f = 1;
    for (; f < r; ) {
      let c = Math.min(f + 128, r), a = c - f, u = n ? t[f] - t[f - 1] | 0 : t[f] - t[f - 1], l = t[f], d = f + 1;
      for (; d < c; ) {
        let p = t[d];
        if ((n ? p - l | 0 : p - l) !== u) break;
        l = p, d++;
      }
      if (d === c) {
        cr(e, u), e.appendUint32(0), f = c;
        continue;
      }
      let A = u;
      o[0] = A;
      for (let p = 1; p < a; p++) {
        let m = n ? t[f + p] - t[f + p - 1] | 0 : t[f + p] - t[f + p - 1];
        o[p] = m, m < A && (A = m);
      }
      cr(e, A);
      for (let p = 0; p < 4; p++) {
        let m = p * 32, h = Math.min(m + 32, a), y = 0;
        for (let g = m; g < h; g++) {
          let I = o[g] - A;
          I > y && (y = I);
        }
        s[p] = ma(y);
      }
      e.appendBytes(s);
      for (let p = 0; p < 4; p++) {
        let m = s[p];
        if (m === 0) continue;
        let h = p * 32, y = Math.min(h + 32, a), g = (_a3 = i[m]) != null ? _a3 : i[m] = new Uint8Array(m * 4), I = 0, x = 0, B = 0;
        if (m <= 25) for (let w = 0; w < 32; w++) {
          let b = h + w < y ? o[h + w] - A : 0;
          for (x |= b << B, B += m; B >= 8; ) g[I++] = x & 255, x >>>= 8, B -= 8;
        }
        else for (let w = 0; w < 32; w++) {
          let b = h + w < y ? o[h + w] - A : 0;
          for (x += b * 2 ** B, B += m; B >= 8; ) g[I++] = x % 256, x = Math.floor(x / 256), B -= 8;
        }
        e.appendBytes(g);
      }
      f = c;
    }
  }
  function ga(e, t, n) {
    let r = t.length;
    e.appendVarInt(128), e.appendVarInt(4), e.appendVarInt(r), e.appendZigZag(BigInt.asIntN(n, BigInt(t[0])));
    let i = new BigInt64Array(128), o = new Uint8Array(4), s = 1;
    for (; s < r; ) {
      let f = Math.min(s + 128, r), c = f - s, a = /* @__PURE__ */ BigInt("0");
      for (let u = 0; u < c; u++) {
        i[u] = BigInt(t[s + u]) - BigInt(t[s + u - 1]), n === 32 && (i[u] = BigInt.asIntN(32, i[u]));
        let l = i[u];
        (u === 0 || l < a) && (a = l);
      }
      e.appendZigZag(a);
      for (let u = 0; u < 4; u++) {
        let l = u * 32, d = Math.min(l + 32, c), A = /* @__PURE__ */ BigInt("0");
        for (let p = l; p < d; p++) {
          let m = i[p] - a;
          m > A && (A = m);
        }
        o[u] = ya(A);
      }
      e.appendBytes(o);
      for (let u = 0; u < 4; u++) {
        let l = o[u];
        if (l === 0) continue;
        let d = u * 32, A = Math.min(d + 32, c), p = /* @__PURE__ */ BigInt("0"), m = 0;
        for (let h = 0; h < 32; h++) {
          let y = d + h < A ? i[d + h] - a : /* @__PURE__ */ BigInt("0");
          for (p |= y << BigInt(m), m += l; m >= 8; ) e.appendUint8(Number(p & /* @__PURE__ */ BigInt("0xff"))), p >>= /* @__PURE__ */ BigInt("8"), m -= 8;
        }
      }
      s = f;
    }
  }
  function cr(e, t) {
    let n = t < 0 ? -t * 2 - 1 : t * 2;
    for (; n >= 128; ) e.appendUint8(n % 128 + 128), n = Math.floor(n / 128);
    e.appendUint8(n);
  }
  function ma(e) {
    return e === 0 ? 0 : e > 4294967295 ? 33 : 32 - Math.clz32(e);
  }
  function oo(e, t) {
    let n = new Int32Array(t.length);
    for (let r = 0; r < t.length; r++) {
      let i = t[r];
      if (!(i instanceof Uint8Array)) throw new Error("deltaLengthByteArray expects Uint8Array values");
      n[r] = i.length;
    }
    Ye(e, n, "INT32");
    for (let r of t) e.appendBytes(r);
  }
  function so(e, t) {
    if (t.length === 0) {
      Ye(e, [], "INT32"), Ye(e, [], "INT32");
      return;
    }
    let n = new Int32Array(t.length), r = new Int32Array(t.length), i = t[0];
    if (!(i instanceof Uint8Array)) throw new Error("deltaByteArray expects Uint8Array values");
    n[0] = 0, r[0] = i.length;
    for (let o = 1; o < t.length; o++) {
      let s = t[o - 1], f = t[o], c;
      if (f === s) c = f.length;
      else {
        if (!(f instanceof Uint8Array)) throw new Error("deltaByteArray expects Uint8Array values");
        c = 0;
        let a = Math.min(s.length, f.length);
        for (; c < a && s[c] === f[c]; ) c++;
      }
      n[o] = c, r[o] = f.length - c;
    }
    Ye(e, n, "INT32"), Ye(e, r, "INT32");
    for (let o = 0; o < t.length; o++) r[o] > 0 && e.appendBytes(t[o].subarray(n[o]));
  }
  function ya(e) {
    if (e === /* @__PURE__ */ BigInt("0")) return 0;
    let t = 0;
    for (; e > /* @__PURE__ */ BigInt("0"); ) t++, e >>= /* @__PURE__ */ BigInt("1");
    return t;
  }
  function Et(e, t, n) {
    let r = e.offset, i = 0, o = 0, s = 0;
    for (; s < t.length; ) {
      let f = 1, c = t[s];
      for (; s + f < t.length && t[s + f] === c; ) f++;
      f >= 8 ? (i && (fo(e, t, o, i, n), i = 0), wa(e, c, f, n), s += f) : (i === 0 && (o = s), i++, s += 8);
    }
    return i && fo(e, t, o, i, n), e.offset - r;
  }
  function wa(e, t, n, r) {
    e.appendVarInt(n << 1);
    let i = r + 7 >> 3;
    for (let o = 0; o < i; o++) e.appendUint8(t >> (o << 3) & 255);
  }
  function fo(e, t, n, r, i) {
    if (e.appendVarInt(r << 1 | 1), i === 0) return;
    let o = (1 << i) - 1, s = 0, f = 0, c = r * 8;
    for (let a = 0; a < c; a++) {
      let u = n + a, l = u < t.length ? t[u] & o : 0;
      for (s |= l << f, f += i; f >= 8; ) e.appendUint8(s & 255), s >>>= 8, f -= 8;
    }
    f > 0 && e.appendUint8(s & 255);
  }
  function on(e, t, n, r) {
    if (n === "BOOLEAN") Ia(e, t);
    else if (n === "INT32") Ea(e, t);
    else if (n === "INT64") Ba(e, t);
    else if (n === "FLOAT") xa(e, t);
    else if (n === "DOUBLE") ba(e, t);
    else if (n === "BYTE_ARRAY") La(e, t);
    else if (n === "FIXED_LEN_BYTE_ARRAY") {
      if (!r) throw new Error("parquet FIXED_LEN_BYTE_ARRAY expected type_length");
      Ta(e, t, r);
    } else throw new Error(`parquet unsupported type: ${n}`);
  }
  function Ia(e, t) {
    let n = 0;
    for (let r = 0; r < t.length; r++) {
      let i = t[r];
      if (typeof i != "boolean") throw new Error("parquet expected boolean value, got " + i);
      let o = r % 8;
      i && (n |= 1 << o), o === 7 && (e.appendUint8(n), n = 0);
    }
    t.length % 8 && e.appendUint8(n);
  }
  function Ea(e, t) {
    for (let n of t) {
      if (!Number.isSafeInteger(n)) throw new Error("parquet expected integer value, got " + n);
      if (n < -2147483648 || n > 2147483647) throw new Error("parquet expected int32 value, got " + n);
      e.appendInt32(n);
    }
  }
  function Ba(e, t) {
    for (let n of t) {
      if (typeof n != "bigint") throw new Error("parquet expected bigint value, got " + n);
      e.appendInt64(n);
    }
  }
  function xa(e, t) {
    for (let n of t) {
      if (typeof n != "number") throw new Error("parquet expected number value, got " + n);
      e.appendFloat32(n);
    }
  }
  function ba(e, t) {
    for (let n of t) {
      if (typeof n != "number") throw new Error("parquet expected number value, got " + n);
      e.appendFloat64(n);
    }
  }
  function La(e, t) {
    for (let n of t) {
      let r = n;
      if (typeof r == "string" && (r = new TextEncoder().encode(n)), !(r instanceof Uint8Array)) throw new Error("parquet expected Uint8Array value, got " + typeof r);
      e.appendUint32(r.length), e.appendBytes(r);
    }
  }
  function Ta(e, t, n) {
    for (let r of t) {
      if (!(r instanceof Uint8Array)) throw new Error("parquet expected Uint8Array value, got " + typeof r);
      if (r.length !== n) throw new Error(`parquet expected Uint8Array of length ${n}`);
      e.appendBytes(r);
    }
  }
  var lo = new TextEncoder(), uo = -(/* @__PURE__ */ BigInt("2") ** /* @__PURE__ */ BigInt("63")), po = /* @__PURE__ */ BigInt("2") ** /* @__PURE__ */ BigInt("63") - /* @__PURE__ */ BigInt("1"), Ua = new Uint8Array([0]), Ca = /* @__PURE__ */ new Set(["value", "typed_value"]), Sa = /* @__PURE__ */ new Map(), _a = pr([]);
  function Ao(e, t, n) {
    if (n == null ? void 0 : n.required) {
      for (let c = 0; c < e.length; c++) if (e[c] === void 0) throw new Error(`required variant column ${n.name} has undefined value at index ${c}`);
    }
    let r = [], i = t && Re(t);
    if (i) {
      let c = /* @__PURE__ */ new Map();
      return e.map((a) => {
        if (a === void 0) return null;
        let u = /* @__PURE__ */ new Set();
        sn(a, u);
        let { metadata: l, keyIndex: d } = Ra(u, c);
        return { metadata: l, ...lr(a, i, d, true, r) };
      });
    }
    let o = Fa(e), s = pr(o), f = /* @__PURE__ */ new Map();
    for (let c = 0; c < o.length; c++) f.set(o[c], c);
    return e.map((c) => c === void 0 ? null : { metadata: s, value: Qe(c, f, r) });
  }
  function lr(e, t, n, r, i) {
    if (e == null) return { value: Ua, typed_value: null };
    if (Array.isArray(t)) {
      if (!Array.isArray(e)) return { value: Qe(e, n, i), typed_value: null };
      let o = t[0];
      return { value: null, typed_value: e.map((s) => lr(s, o, n, false, i)) };
    }
    if (typeof t == "object") {
      if (typeof e != "object" || Array.isArray(e) || e instanceof Date || e instanceof Uint8Array) return { value: Qe(e, n, i), typed_value: null };
      let o = {}, s = false;
      for (let l of Object.keys(e)) l in t || e[l] === void 0 || (o[l] = e[l], s = true);
      if (s && !r) return { value: Qe(e, n, i), typed_value: null };
      let f = Object.keys(t);
      if (f.some((l) => (!Object.prototype.hasOwnProperty.call(e, l) || e[l] === void 0) && n.has(l))) return { value: Qe(e, n, i), typed_value: null };
      let a = {};
      for (let l of f) !Object.prototype.hasOwnProperty.call(e, l) || e[l] === void 0 || (a[l] = lr(e[l], t[l], n, false, i));
      return { value: s ? Qe(o, n, i) : null, typed_value: a };
    }
    return Na(e, t) ? { value: null, typed_value: e } : { value: Qe(e, n, i), typed_value: null };
  }
  function Ra(e, t) {
    if (e.size === 0) return { metadata: _a, keyIndex: Sa };
    let n = [...e].sort(), r = n.join("\0"), i = t.get(r);
    if (i) return i;
    let o = pr(n), s = /* @__PURE__ */ new Map();
    for (let c = 0; c < n.length; c++) s.set(n[c], c);
    let f = { metadata: o, keyIndex: s };
    return t.set(r, f), f;
  }
  function Na(e, t) {
    if (e == null) return false;
    switch (t) {
      case "BOOLEAN":
        return typeof e == "boolean";
      case "INT32":
        return typeof e == "number" && Number.isInteger(e) && e >= -2147483648 && e <= 2147483647;
      case "INT64":
        return typeof e == "bigint" && e >= uo && e <= po;
      case "FLOAT":
        return typeof e == "number";
      case "DOUBLE":
        return typeof e == "number";
      case "STRING":
        return typeof e == "string";
      case "TIMESTAMP":
        return e instanceof Date;
      default:
        return false;
    }
  }
  var ao = 3, Oa = 256;
  function ho(e) {
    let t = dr(e, 0);
    if (t === void 0 || typeof t != "object") return;
    let n = Re(t);
    if (!(n === void 0 || ur(n) > Oa)) return n;
  }
  function ur(e) {
    if (Array.isArray(e)) return e.length ? ur(e[0]) : 0;
    if (e && typeof e == "object") {
      let t = 0;
      for (let n of Object.keys(e)) t += ur(e[n]);
      return t;
    }
    return 1;
  }
  function dr(e, t) {
    let n = [];
    for (let i of e) i != null && n.push(i);
    if (!n.length) return;
    if (n.some(co)) {
      if (t >= ao) return;
      let i = /* @__PURE__ */ new Map();
      for (let s of n) if (co(s)) for (let [f, c] of Object.entries(s)) {
        if (c === void 0) continue;
        let a = i.get(f);
        a ? a.push(c) : i.set(f, [c]);
      }
      let o = {};
      for (let [s, f] of i) {
        let c = dr(f, t + 1);
        c !== void 0 && (o[s] = c);
      }
      return Object.keys(o).length > 0 ? o : void 0;
    }
    if (n.every(Array.isArray)) {
      if (t >= ao) return;
      let i = [];
      for (let s of n) for (let f of s) i.push(f);
      let o = dr(i, t + 1);
      return o === void 0 ? void 0 : [o];
    }
    let r;
    for (let i of n) {
      if (Array.isArray(i)) return;
      let o = i instanceof Date ? "date" : typeof i;
      if (r === void 0) r = o;
      else if (r !== o) return;
    }
    return r ? Pa(r) : void 0;
  }
  function co(e) {
    return typeof e == "object" && e !== null && !Array.isArray(e) && !(e instanceof Date) && !(e instanceof Uint8Array);
  }
  function Re(e) {
    if (Array.isArray(e)) {
      let t = e.length ? Re(e[0]) : void 0;
      return t === void 0 ? void 0 : [t];
    }
    if (typeof e == "object") {
      let t = {};
      for (let [n, r] of Object.entries(e)) {
        if (Ca.has(n)) continue;
        let i = Re(r);
        i !== void 0 && (t[n] = i);
      }
      return Object.keys(t).length > 0 ? t : void 0;
    }
    return e;
  }
  function Pa(e) {
    switch (e) {
      case "boolean":
        return "BOOLEAN";
      case "string":
        return "STRING";
      case "number":
        return "DOUBLE";
      case "bigint":
        return "INT64";
      case "date":
        return "TIMESTAMP";
      default:
        return;
    }
  }
  function Fa(e) {
    let t = /* @__PURE__ */ new Set();
    return sn(e, t), [...t].sort();
  }
  function sn(e, t) {
    if (e != null) {
      if (Array.isArray(e)) {
        for (let n of e) sn(n, t);
        return;
      }
      if (!(e instanceof Date || e instanceof Uint8Array) && typeof e == "object") for (let n of Object.keys(e)) t.add(n), sn(e[n], t);
    }
  }
  function pr(e) {
    let t = e.length, n = new Array(t), r = 0;
    for (let u = 0; u < t; u++) {
      let l = lo.encode(e[u]);
      n[u] = l, r += l.length;
    }
    let i = fn(r), o = 17 | i - 1 << 6, s = 1 + i + (t + 1) * i + r, f = new Uint8Array(s), c = 0;
    f[c++] = o;
    for (let u = 0; u < i; u++) f[c++] = t >> u * 8 & 255;
    let a = 0;
    for (let u = 0; u < t; u++) {
      for (let l = 0; l < i; l++) f[c++] = a >> l * 8 & 255;
      a += n[u].length;
    }
    for (let u = 0; u < i; u++) f[c++] = a >> u * 8 & 255;
    for (let u = 0; u < t; u++) f.set(n[u], c), c += n[u].length;
    return f;
  }
  function Qe(e, t, n) {
    let r = new z(8);
    return Ar(e, r, t, n), r.getBytes();
  }
  function Ar(e, t, n, r) {
    if (e == null) {
      t.appendUint8(0);
      return;
    }
    if (e === true) {
      t.appendUint8(4);
      return;
    }
    if (e === false) {
      t.appendUint8(8);
      return;
    }
    if (typeof e == "bigint") {
      if (e < uo || e > po) throw new RangeError(`variant bigint out of int64 range: ${e}`);
      t.appendUint8(24), t.appendInt64(e);
      return;
    }
    if (typeof e == "number") {
      if (Number.isInteger(e)) {
        if (e >= -128 && e <= 127) {
          t.appendUint8(12), t.appendUint8(e & 255);
          return;
        }
        if (e >= -32768 && e <= 32767) {
          t.appendUint8(16), an(t, e, 2);
          return;
        }
        if (e >= -2147483648 && e <= 2147483647) {
          t.appendUint8(20), t.appendInt32(e);
          return;
        }
      }
      t.appendUint8(28), t.appendFloat64(e);
      return;
    }
    if (typeof e == "string") {
      let i = lo.encode(e);
      i.length <= 63 ? (t.appendUint8(i.length << 2 | 1), t.appendBytes(i)) : (t.appendUint8(64), t.appendUint32(i.length), t.appendBytes(i));
      return;
    }
    if (e instanceof Date) {
      t.appendUint8(52), t.appendInt64(BigInt(e.getTime()) * /* @__PURE__ */ BigInt("1000"));
      return;
    }
    if (e instanceof Uint8Array) {
      t.appendUint8(60), t.appendUint32(e.length), t.appendBytes(e);
      return;
    }
    if (Array.isArray(e)) {
      Da(e, t, n, r);
      return;
    }
    if (typeof e == "object") {
      Ma(e, t, n, r);
      return;
    }
    throw new Error(`variant cannot encode value: ${e}`);
  }
  function Ma(e, t, n, r) {
    var _a3;
    let i = Object.keys(e).filter((d) => e[d] !== void 0).map((d) => {
      let A = n.get(d);
      if (A === void 0) throw new Error(`variant key not in dictionary: ${d}`);
      return { id: A, key: d };
    });
    i.sort((d, A) => d.id - A.id);
    let o = i.length, s = o > 0 ? i[o - 1].id : 0, f = fn(s), c = (_a3 = r.pop()) != null ? _a3 : new z(8), a = new Array(o + 1);
    a[0] = 0;
    for (let d = 0; d < o; d++) Ar(e[i[d].key], c, n, r), a[d + 1] = c.index;
    let u = fn(a[o]), l = o > 255 ? 1 : 0;
    t.appendUint8((u - 1 | f - 1 << 2 | l << 4) << 2 | 2), l ? t.appendUint32(o) : t.appendUint8(o);
    for (let { id: d } of i) an(t, d, f);
    for (let d of a) an(t, d, u);
    t.appendBytes(c.getBytes()), c.index = 0, c.offset = 0, r.push(c);
  }
  function Da(e, t, n, r) {
    var _a3;
    let i = e.length, o = (_a3 = r.pop()) != null ? _a3 : new z(8), s = new Array(i + 1);
    s[0] = 0;
    for (let a = 0; a < i; a++) Ar(e[a], o, n, r), s[a + 1] = o.index;
    let f = fn(s[i]), c = i > 255 ? 1 : 0;
    t.appendUint8((f - 1 | c << 2) << 2 | 3), c ? t.appendUint32(i) : t.appendUint8(i);
    for (let a of s) an(t, a, f);
    t.appendBytes(o.getBytes()), o.index = 0, o.offset = 0, r.push(o);
  }
  function fn(e) {
    return e <= 255 ? 1 : e <= 65535 ? 2 : e <= 16777215 ? 3 : 4;
  }
  function an(e, t, n) {
    for (let r = 0; r < n; r++) e.appendUint8(t >> r * 8 & 255);
  }
  function go({ columnData: e, schemaOverrides: t }) {
    let n = [{ name: "root", num_children: e.length }];
    for (let { name: r, data: i, type: o, nullable: s, shredding: f } of e) if (t == null ? void 0 : t[r]) {
      let c = t[r];
      if (o || s !== void 0) throw new Error(`cannot provide both type and schema override for column ${r}`);
      if (c.name !== r) throw new Error(`schema override for column ${r} must have matching name, got ${c.name}`);
      if (c.type === "FIXED_LEN_BYTE_ARRAY" && !c.type_length) throw new Error("schema override for FIXED_LEN_BYTE_ARRAY must include type_length");
      if (c.num_children) throw new Error("schema override does not support nested types");
      n.push(c);
    } else if (o === "VARIANT") {
      let c = s === false ? "REQUIRED" : "OPTIONAL", a = f && f !== true ? Re(f) : void 0;
      a ? n.push({ name: r, repetition_type: c, num_children: 3, logical_type: { type: "VARIANT" } }, { name: "metadata", type: "BYTE_ARRAY", repetition_type: "REQUIRED" }, { name: "value", type: "BYTE_ARRAY", repetition_type: "OPTIONAL" }, ...hr(a)) : n.push({ name: r, repetition_type: c, num_children: 2, logical_type: { type: "VARIANT" } }, { name: "metadata", type: "BYTE_ARRAY", repetition_type: "REQUIRED" }, { name: "value", type: "BYTE_ARRAY", repetition_type: "OPTIONAL" });
    } else if (o === "FILE") {
      let c = s === false ? "REQUIRED" : "OPTIONAL";
      n.push({ name: r, repetition_type: c, num_children: 6, logical_type: { type: "FILE" } }, { name: "uri", type: "BYTE_ARRAY", converted_type: "UTF8", repetition_type: "OPTIONAL" }, { name: "offset", type: "INT64", repetition_type: "OPTIONAL" }, { name: "size", type: "INT64", repetition_type: "OPTIONAL" }, { name: "content_type", type: "BYTE_ARRAY", converted_type: "UTF8", repetition_type: "OPTIONAL" }, { name: "checksum", type: "BYTE_ARRAY", converted_type: "UTF8", repetition_type: "OPTIONAL" }, { name: "inline", type: "BYTE_ARRAY", repetition_type: "OPTIONAL" });
    } else o ? n.push(Ya(r, o, s)) : n.push(Qa(r, i.slice(0, 1e3)));
    return n;
  }
  function hr(e) {
    if (Array.isArray(e)) return [{ name: "typed_value", repetition_type: "OPTIONAL", converted_type: "LIST", num_children: 1 }, { name: "list", repetition_type: "REPEATED", num_children: 1 }, { name: "element", repetition_type: "REQUIRED", num_children: 2 }, { name: "value", type: "BYTE_ARRAY", repetition_type: "OPTIONAL" }, ...hr(e[0])];
    if (typeof e == "object") {
      let t = Object.keys(e), n = [{ name: "typed_value", repetition_type: "OPTIONAL", num_children: t.length }];
      for (let r of t) n.push({ name: r, repetition_type: "OPTIONAL", num_children: 2 }, { name: "value", type: "BYTE_ARRAY", repetition_type: "OPTIONAL" }, ...hr(e[r]));
      return n;
    }
    return [va(e)];
  }
  function va(e) {
    switch (e) {
      case "STRING":
        return { name: "typed_value", type: "BYTE_ARRAY", converted_type: "UTF8", repetition_type: "OPTIONAL" };
      case "INT32":
        return { name: "typed_value", type: "INT32", repetition_type: "OPTIONAL" };
      case "INT64":
        return { name: "typed_value", type: "INT64", repetition_type: "OPTIONAL" };
      case "DOUBLE":
        return { name: "typed_value", type: "DOUBLE", repetition_type: "OPTIONAL" };
      case "FLOAT":
        return { name: "typed_value", type: "FLOAT", repetition_type: "OPTIONAL" };
      case "BOOLEAN":
        return { name: "typed_value", type: "BOOLEAN", repetition_type: "OPTIONAL" };
      case "TIMESTAMP":
        return { name: "typed_value", type: "INT64", converted_type: "TIMESTAMP_MICROS", repetition_type: "OPTIONAL" };
      default:
        throw new Error(`unsupported shredded field type: ${e}`);
    }
  }
  function Ya(e, t, n) {
    let r = n === false ? "REQUIRED" : "OPTIONAL";
    return t === "STRING" ? { name: e, type: "BYTE_ARRAY", converted_type: "UTF8", repetition_type: r } : t === "JSON" ? { name: e, type: "BYTE_ARRAY", converted_type: "JSON", repetition_type: r } : t === "TIMESTAMP" ? { name: e, type: "INT64", converted_type: "TIMESTAMP_MILLIS", repetition_type: r } : t === "UUID" ? { name: e, type: "FIXED_LEN_BYTE_ARRAY", type_length: 16, logical_type: { type: "UUID" }, repetition_type: r } : t === "FLOAT16" ? { name: e, type: "FIXED_LEN_BYTE_ARRAY", type_length: 2, logical_type: { type: "FLOAT16" }, repetition_type: r } : t === "GEOMETRY" ? { name: e, type: "BYTE_ARRAY", logical_type: { type: "GEOMETRY" }, repetition_type: r } : t === "GEOGRAPHY" ? { name: e, type: "BYTE_ARRAY", logical_type: { type: "GEOGRAPHY" }, repetition_type: r } : { name: e, type: t, repetition_type: r };
  }
  function Qa(e, t) {
    let n, r = "REQUIRED", i;
    if (t instanceof Int32Array) return { name: e, type: "INT32", repetition_type: r };
    if (t instanceof BigInt64Array) return { name: e, type: "INT64", repetition_type: r };
    if (t instanceof Float32Array) return { name: e, type: "FLOAT", repetition_type: r };
    if (t instanceof Float64Array) return { name: e, type: "DOUBLE", repetition_type: r };
    for (let o of t) if (o == null) r = "OPTIONAL";
    else {
      let s, f;
      if (typeof o == "boolean") s = "BOOLEAN";
      else if (typeof o == "bigint") s = "INT64";
      else if (Number.isInteger(o)) s = "INT32";
      else if (typeof o == "number") s = "DOUBLE";
      else if (o instanceof Uint8Array) s = "BYTE_ARRAY";
      else if (typeof o == "string") s = "BYTE_ARRAY", f = "UTF8";
      else if (o instanceof Date) s = "INT64", f = "TIMESTAMP_MILLIS";
      else if (typeof o == "object") s = "BYTE_ARRAY", f = "JSON";
      else throw new Error(`cannot determine parquet type for: ${o}`);
      if (n === void 0) n = s, i = f;
      else if (n === "INT32" && s === "DOUBLE") n = "DOUBLE";
      else {
        if (n === "DOUBLE" && s === "INT32") continue;
        if (n !== s || i !== f) throw new Error(`parquet cannot write mixed types: ${i != null ? i : n} and ${f != null ? f : s}`);
      }
    }
    return n || (n = "BYTE_ARRAY", r = "OPTIONAL"), { name: e, type: n, repetition_type: r, converted_type: i };
  }
  function mo(e) {
    let t = 0;
    for (let n of e) n.repetition_type === "REPEATED" && t++;
    return t;
  }
  function cn(e) {
    let t = oe({ schema: e }), n = /* @__PURE__ */ new Map();
    return (r) => {
      let i = t, o = [i];
      for (let s of r) {
        let f = n.get(i);
        if (!f) {
          f = /* @__PURE__ */ new Map();
          for (let a of i.children) f.has(a.element.name) || f.set(a.element.name, a);
          n.set(i, f);
        }
        let c = f.get(s);
        if (!c) throw new Error(`parquet schema element not found: ${r}`);
        o.push(c), i = c;
      }
      return o;
    };
  }
  function yo(e, t, n, r) {
    let i = t.length, o, s;
    if (n === "FLOAT") {
      let f = t instanceof Float32Array ? t : new Float32Array(gr(t));
      o = new Uint8Array(f.buffer, f.byteOffset, f.byteLength), s = 4;
    } else if (n === "DOUBLE") {
      let f = t instanceof Float64Array ? t : new Float64Array(gr(t));
      o = new Uint8Array(f.buffer, f.byteOffset, f.byteLength), s = 8;
    } else if (n === "INT32") {
      let f = t instanceof Int32Array ? t : new Int32Array(gr(t));
      o = new Uint8Array(f.buffer, f.byteOffset, f.byteLength), s = 4;
    } else if (n === "INT64") {
      let f = ka(t);
      o = new Uint8Array(f.buffer, f.byteOffset, f.byteLength), s = 8;
    } else if (n === "FIXED_LEN_BYTE_ARRAY") {
      if (!r) throw new Error("parquet byte_stream_split missing type_length");
      s = r, o = new Uint8Array(i * s);
      for (let f = 0; f < i; f++) o.set(t[f], f * s);
    } else throw new Error(`parquet byte_stream_split unsupported type: ${n}`);
    for (let f = 0; f < s; f++) for (let c = 0; c < i; c++) e.appendUint8(o[c * s + f]);
  }
  function gr(e) {
    if (Array.isArray(e) && e.every((t) => typeof t == "number")) return e;
    throw new Error("Expected number array for BYTE_STREAM_SPLIT encoding");
  }
  function ka(e) {
    if (e instanceof BigInt64Array) return e;
    if (Array.isArray(e) && e.every((t) => typeof t == "bigint")) return new BigInt64Array(e);
    throw new Error("Expected bigint array for BYTE_STREAM_SPLIT encoding");
  }
  function wo({ writer: e, column: t, encoding: n, pageData: r }) {
    var _a3, _b;
    let { columnName: i, element: o, codec: s, compressors: f } = t, { type: c, type_length: a, repetition_type: u } = o;
    if (!c) throw new Error(`column ${i} cannot determine type`);
    if (u === "REPEATED") throw new Error(`column ${i} repeated types not supported`);
    let l = new z(), { definition_levels_byte_length: d, repetition_levels_byte_length: A, num_nulls: p, num_values: m, num_rows: h } = qa(l, t, r), y = p ? r.values.filter((b) => b != null) : r.values, g = new z();
    if (n === "PLAIN") on(g, y, c, a);
    else if (n === "RLE") {
      if (c !== "BOOLEAN") throw new Error("RLE encoding only supported for BOOLEAN type");
      let b = new z();
      Et(b, y, 1), g.appendUint32(b.offset), g.appendBytes(b.getBytes());
    } else if (n === "PLAIN_DICTIONARY" || n === "RLE_DICTIONARY") {
      let b = 0;
      for (let C of y) C > b && (b = C);
      let L = Math.ceil(Math.log2(b + 1));
      g.appendUint8(L), Et(g, y, L);
    } else if (n === "DELTA_BINARY_PACKED") {
      if (c !== "INT32" && c !== "INT64") throw new Error("DELTA_BINARY_PACKED encoding only supported for INT32 and INT64 types");
      Ye(g, y, c);
    } else if (n === "DELTA_LENGTH_BYTE_ARRAY") {
      if (c !== "BYTE_ARRAY") throw new Error("DELTA_LENGTH_BYTE_ARRAY encoding only supported for BYTE_ARRAY type");
      oo(g, y);
    } else if (n === "DELTA_BYTE_ARRAY") {
      if (c !== "BYTE_ARRAY") throw new Error("DELTA_BYTE_ARRAY encoding only supported for BYTE_ARRAY type");
      so(g, y);
    } else if (n === "BYTE_STREAM_SPLIT") yo(g, y, c, a);
    else if (n === "ALP") {
      if (c !== "FLOAT" && c !== "DOUBLE") throw new Error("ALP encoding only supported for FLOAT and DOUBLE types");
      no(g, y, c);
    } else throw new Error(`parquet unsupported encoding: ${n}`);
    let I = g.getBytes(), x = (_b = (_a3 = f[s]) == null ? void 0 : _a3.call(f, I)) != null ? _b : I, B = e.offset;
    mr(e, { type: "DATA_PAGE_V2", uncompressed_page_size: l.offset + g.offset, compressed_page_size: l.offset + x.length, data_page_header_v2: { num_values: m, num_nulls: p, num_rows: h, encoding: n, definition_levels_byte_length: d, repetition_levels_byte_length: A, is_compressed: !!s } });
    let w = e.offset - B;
    return e.appendBytes(l.getBytes()), e.appendBytes(x), w + l.offset + g.offset;
  }
  function mr(e, t) {
    let n = { field_1: Te.indexOf(t.type), field_2: t.uncompressed_page_size, field_3: t.compressed_page_size, field_4: t.crc, field_5: t.data_page_header && { field_1: t.data_page_header.num_values, field_2: Z.indexOf(t.data_page_header.encoding), field_3: Z.indexOf(t.data_page_header.definition_level_encoding), field_4: Z.indexOf(t.data_page_header.repetition_level_encoding) }, field_7: t.dictionary_page_header && { field_1: t.dictionary_page_header.num_values, field_2: Z.indexOf(t.dictionary_page_header.encoding) }, field_8: t.data_page_header_v2 && { field_1: t.data_page_header_v2.num_values, field_2: t.data_page_header_v2.num_nulls, field_3: t.data_page_header_v2.num_rows, field_4: Z.indexOf(t.data_page_header_v2.encoding), field_5: t.data_page_header_v2.definition_levels_byte_length, field_6: t.data_page_header_v2.repetition_levels_byte_length, field_7: t.data_page_header_v2.is_compressed ? void 0 : false } };
    be(e, n);
  }
  function qa(e, t, n) {
    let { schemaPath: r } = t, { values: i, definitionLevels: o, repetitionLevels: s, maxDefinitionLevel: f } = n, c = o.length || i.length, a = 0, u = 0;
    if (s.length) for (let p = 0; p < s.length; p++) s[p] === 0 && u++;
    else u = i.length;
    if (o.length) for (let p = 0; p < o.length; p++) o[p] < f && a++;
    let l = mo(r), d = 0;
    if (l) {
      let p = Math.ceil(Math.log2(l + 1));
      d = Et(e, s, p);
    }
    let A = 0;
    if (f) {
      let p = Math.ceil(Math.log2(f + 1));
      A = Et(e, o, p);
    }
    return { definition_levels_byte_length: A, repetition_levels_byte_length: d, num_values: c, num_nulls: a, num_rows: u };
  }
  var Va = new TextEncoder();
  function ln(e, t, n) {
    if (e == null) return 0;
    if (t === "BOOLEAN") return 0.125;
    if (t === "INT32" || t === "FLOAT") return 4;
    if (t === "INT64" || t === "DOUBLE") return 8;
    if (t === "INT96") return 12;
    if (t === "FIXED_LEN_BYTE_ARRAY") return n != null ? n : 0;
    if (t === "BYTE_ARRAY") {
      if (e instanceof Uint8Array) return e.byteLength;
      if (typeof e == "string") return e.length;
    }
    return 0;
  }
  function Io(e) {
    let t = 2166136261;
    for (let n = 0; n < e.length; n++) t ^= e[n], t = Math.imul(t, 16777619);
    return t >>> 0;
  }
  function Ga(e, t) {
    if (e.length !== t.length) return false;
    for (let n = 0; n < e.length; n++) if (e[n] !== t[n]) return false;
    return true;
  }
  var Wa = 0.9;
  function Eo(e, t, n, r, i, o) {
    if (r && r !== "RLE_DICTIONARY") return {};
    if (t === "BOOLEAN") return {};
    let s = r === "RLE_DICTIONARY", f = t === "BYTE_ARRAY" ? 4 : 0;
    if (!s) {
      let B = Math.min(e.length, 1e3), w = /* @__PURE__ */ new Map(), b = /* @__PURE__ */ new Map(), L = 0, C = 0;
      for (let R = 0; R < B; R++) {
        let O = B === 1 ? 0 : Math.floor(R * (e.length - 1) / (B - 1)), P = e[O], S = P;
        P instanceof Uint8Array && (S = b.get(P), S === void 0 && (S = Io(P), b.set(P, S)));
        let _ = w.get(S);
        _ === void 0 && (_ = ln(P, t, n) + (P == null ? 0 : f), w.set(S, _), L += _), C += _;
      }
      if (!C || L / C > Wa) return {};
    }
    let c = [], a = new Array(e.length), u = /* @__PURE__ */ new Map(), l = [], d = /* @__PURE__ */ new Map(), A = 0, p = 0, m = 0, h = 0;
    for (let B = 0; B < e.length; B++) {
      let w = e[B];
      if (w == null) {
        if (o) throw new Error("parquet required value is undefined");
        continue;
      }
      h++;
      let b;
      if (w instanceof Uint8Array) {
        if (m += w.byteLength, b = u.get(w), b !== void 0) {
          a[B] = b;
          continue;
        }
        let L = Io(w), C = d.get(L);
        if (C) {
          for (let R of C) if (Ga(c[R], w)) {
            b = R;
            break;
          }
        }
        if (b === void 0) {
          if (A += w.byteLength, !s && i && (p += w.byteLength, p > i)) return {};
          b = c.length, c.push(w), C ? C.push(b) : d.set(L, [b]);
        }
        u.set(w, b);
      } else {
        b = u.get(w);
        let L = b === void 0 ? ln(w, t, n) : l[b];
        if (m += L, b === void 0) {
          if (A += L, !s && i && (p += typeof w == "string" ? Va.encode(w).byteLength : L, p > i)) return {};
          b = c.length, c.push(w), l[b] = L, u.set(w, b);
        }
      }
      a[B] = b;
    }
    let y = Math.ceil(Math.log2(c.length)), g = Math.ceil(h * y / 8), I = m + h * f, x = A + c.length * f;
    return !s && 2 * (x + g) > I ? {} : { dictionary: c, indexes: a };
  }
  function Bo(e, t, n) {
    var _a3, _b;
    let { element: r, codec: i, compressors: o } = t, { type: s, type_length: f } = r;
    if (!s) throw new Error(`column ${t.columnName} cannot determine type`);
    let c = new z();
    on(c, n, s, f);
    let a = c.getBytes(), u = (_b = (_a3 = o[i]) == null ? void 0 : _a3.call(o, a)) != null ? _b : a, l = e.offset;
    mr(e, { type: "DICTIONARY_PAGE", uncompressed_page_size: a.byteLength, compressed_page_size: u.byteLength, dictionary_page_header: { num_values: n.length, encoding: "PLAIN" } });
    let d = e.offset - l;
    return e.appendBytes(u), d + a.byteLength;
  }
  function xo(e) {
    let t = /* @__PURE__ */ new Set(), n;
    for (let c of e) if (c != null) {
      if (typeof c != "object") throw new Error("geospatial column expects GeoJSON geometries");
      n = bo(n, c), t.add(za(c));
    }
    let r, { xmin: i, ymin: o, xmax: s, ymax: f } = n != null ? n : {};
    if (i !== void 0 && o !== void 0 && s !== void 0 && f !== void 0 && (r = { ...n, xmin: i, ymin: o, xmax: s, ymax: f }), t.size || r) return { bbox: r, geospatial_types: t.size ? Array.from(t).sort((c, a) => c - a) : [] };
  }
  function bo(e, t) {
    if (t.type === "GeometryCollection") {
      for (let n of t.geometries || []) e = bo(e, n);
      return e;
    }
    return Lo(e, t.coordinates);
  }
  function Lo(e, t) {
    if (typeof t[0] == "number") return e = un(e, "xmin", "xmax", t[0]), e = un(e, "ymin", "ymax", t[1]), t.length > 2 && (e = un(e, "zmin", "zmax", t[2])), t.length > 3 && (e = un(e, "mmin", "mmax", t[3])), e;
    for (let n of t) e = Lo(e, n);
    return e;
  }
  function un(e, t, n, r) {
    if (r === void 0 || !Number.isFinite(r)) return e;
    e || (e = {});
    let i = e[t], o = e[n];
    return (i === void 0 || r < i) && (e[t] = r), (o === void 0 || r > o) && (e[n] = r), e;
  }
  function za(e) {
    let t = Ha[e.type];
    if (t === void 0) throw new Error(`unknown geometry type: ${e.type}`);
    let n = To(e);
    if (n === 2) return t;
    if (n === 3) return t + 1e3;
    if (n === 4) return t + 3e3;
    throw new Error(`unsupported geometry dimensions: ${n}`);
  }
  var Ha = { Point: 1, LineString: 2, Polygon: 3, MultiPoint: 4, MultiLineString: 5, MultiPolygon: 6, GeometryCollection: 7 };
  function To(e) {
    if (e.type === "GeometryCollection") {
      let t = 0;
      for (let n of e.geometries || []) t = Math.max(t, To(n));
      return t || 2;
    }
    return Uo(e.coordinates);
  }
  function Uo(e) {
    if (!e.length) return 2;
    if (typeof e[0] == "number") return e.length;
    let t = 0;
    for (let n of e) t = Math.max(t, Uo(n));
    return t || 2;
  }
  function So(e) {
    let t = new z();
    return Bt(t, e), t.getBytes();
  }
  function Bt(e, t) {
    if (typeof t != "object") throw new Error("geometry values must be GeoJSON geometries");
    let n = Za(t.type), r = Ro(t), i = 0;
    if (r === 3) i = 1;
    else if (r === 4) i = 3;
    else if (r > 4) throw new Error(`unsupported geometry dimensions: ${r}`);
    if (e.appendUint8(1), e.appendUint32(n + i * 1e3), t.type === "Point") _o(e, t.coordinates, r);
    else if (t.type === "LineString") Co(e, t.coordinates, r);
    else if (t.type === "Polygon") {
      e.appendUint32(t.coordinates.length);
      for (let o of t.coordinates) Co(e, o, r);
    } else if (t.type === "MultiPoint") {
      e.appendUint32(t.coordinates.length);
      for (let o of t.coordinates) Bt(e, { type: "Point", coordinates: o });
    } else if (t.type === "MultiLineString") {
      e.appendUint32(t.coordinates.length);
      for (let o of t.coordinates) Bt(e, { type: "LineString", coordinates: o });
    } else if (t.type === "MultiPolygon") {
      e.appendUint32(t.coordinates.length);
      for (let o of t.coordinates) Bt(e, { type: "Polygon", coordinates: o });
    } else if (t.type === "GeometryCollection") {
      e.appendUint32(t.geometries.length);
      for (let o of t.geometries) Bt(e, o);
    } else throw new Error("unsupported geometry type");
  }
  function _o(e, t, n) {
    if (t.length < n) throw new Error("geometry position dimensions mismatch");
    for (let r = 0; r < n; r++) e.appendFloat64(t[r]);
  }
  function Co(e, t, n) {
    e.appendUint32(t.length);
    for (let r of t) _o(e, r, n);
  }
  function Za(e) {
    if (e === "Point") return 1;
    if (e === "LineString") return 2;
    if (e === "Polygon") return 3;
    if (e === "MultiPoint") return 4;
    if (e === "MultiLineString") return 5;
    if (e === "MultiPolygon") return 6;
    if (e === "GeometryCollection") return 7;
    throw new Error(`unknown geometry type: ${e}`);
  }
  function Ro(e) {
    if (e.type === "GeometryCollection") {
      let t = 0;
      for (let n of e.geometries) t = Math.max(t, Ro(n));
      return t || 2;
    }
    return No(e.coordinates);
  }
  function No(e) {
    if (!Array.isArray(e) || !e.length) return 2;
    if (typeof e[0] == "number") return e.length;
    let t = 0;
    for (let n of e) t = Math.max(t, No(n));
    return t || 2;
  }
  var Fo = 864e5;
  function Oo(e, t) {
    let n = /* @__PURE__ */ new Map();
    return Array.from(e, (r) => {
      if (n.has(r)) return n.get(r);
      let i = t(r);
      return n.set(r, i), i;
    });
  }
  function xt(e, t) {
    let { type: n, converted_type: r, logical_type: i } = e;
    if (r === "DECIMAL") {
      let o = 10 ** (e.scale || 0);
      return Array.from(t, (s) => {
        if (s == null) return s;
        if (typeof s == "bigint") return yr(e, s);
        if (typeof s != "number") throw new Error("DECIMAL must be a number or bigint");
        return yr(e, BigInt(Math.round(s * o)));
      });
    }
    if (r === "DATE") return Array.from(t).map((o) => o instanceof Date ? Math.floor(o.getTime() / Fo) : o);
    if (r === "TIMESTAMP_MILLIS") return Array.from(t).map((o) => o == null ? o : o instanceof Date ? BigInt(o.getTime()) : BigInt(o));
    if (r === "TIMESTAMP_MICROS") return Array.from(t).map((o) => o == null ? o : o instanceof Date ? BigInt(o.getTime() * 1e3) : BigInt(o));
    if (r === "JSON") {
      if (!Array.isArray(t)) throw new Error("JSON must be an array");
      let o = new TextEncoder();
      return Oo(t, (s) => s == null ? s : o.encode(JSON.stringify(lt(s))));
    }
    if (r === "UTF8") {
      if (!Array.isArray(t)) throw new Error("strings must be an array");
      let o = new TextEncoder();
      return t.map((s) => typeof s == "string" ? o.encode(s) : s);
    }
    if (r === "UINT_32" || (i == null ? void 0 : i.type) === "INTEGER" && i.bitWidth === 32 && !i.isSigned) return t instanceof Uint32Array ? t : t instanceof Int32Array ? new Uint32Array(t.buffer, t.byteOffset, t.length) : Array.from(t).map((o) => {
      if (o == null) return o;
      if (!Number.isSafeInteger(o)) throw new Error("expected integer value, got " + o);
      if (o < 0 || o > 4294967295) throw new Error("expected uint32 value, got " + o);
      return o > 2147483647 ? o - 4294967296 : o;
    });
    if ((i == null ? void 0 : i.type) === "FLOAT16") {
      if (n !== "FIXED_LEN_BYTE_ARRAY") throw new Error("FLOAT16 must be FIXED_LEN_BYTE_ARRAY type");
      if (e.type_length !== 2) throw new Error("FLOAT16 expected type_length to be 2 bytes");
      return Array.from(t).map(qo);
    }
    if ((i == null ? void 0 : i.type) === "UUID") {
      if (!Array.isArray(t)) throw new Error("UUID must be an array");
      if (n !== "FIXED_LEN_BYTE_ARRAY") throw new Error("UUID must be FIXED_LEN_BYTE_ARRAY type");
      if (e.type_length !== 16) throw new Error("UUID expected type_length to be 16 bytes");
      return t.map(Mo);
    }
    if ((i == null ? void 0 : i.type) === "TIMESTAMP") return Array.from(t).map((o) => {
      if (o == null) return o;
      if (o instanceof Date) {
        let s = BigInt(o.getTime());
        return i.unit === "NANOS" ? s * /* @__PURE__ */ BigInt("1000000") : i.unit === "MICROS" ? s * /* @__PURE__ */ BigInt("1000") : s;
      }
      return BigInt(o);
    });
    if ((i == null ? void 0 : i.type) === "GEOMETRY" || (i == null ? void 0 : i.type) === "GEOGRAPHY") {
      if (!Array.isArray(t)) throw new Error("geometry must be an array");
      return Oo(t, (o) => o == null ? o : So(o));
    }
    return t;
  }
  function Mo(e) {
    if (e != null) {
      if (e instanceof Uint8Array) return e;
      if (typeof e == "string") {
        if (!/^[0-9a-f]{8}-?[0-9a-f]{4}-?[0-9a-f]{4}-?[0-9a-f]{4}-?[0-9a-f]{12}$/i.test(e)) throw new Error("UUID must be a valid UUID string");
        e = e.replace(/-/g, "").toLowerCase();
        let n = new Uint8Array(16);
        for (let r = 0; r < 16; r++) n[r] = parseInt(e.slice(r * 2, r * 2 + 2), 16);
        return n;
      }
      throw new Error("UUID must be a string or Uint8Array");
    }
  }
  var Do = 16, Ka = new TextDecoder("utf-8", { fatal: true, ignoreBOM: true });
  function vo(e, t, n, r) {
    var _a3;
    return e.length <= r || !Yo(t) ? e : (_a3 = ja(t) ? Ja(e, n, r) : Qo(e, n, r)) != null ? _a3 : e;
  }
  function Yo({ type: e, converted_type: t, logical_type: n }) {
    return e !== "BYTE_ARRAY" || t === "DECIMAL" || t === "JSON" || t === "BSON" ? false : (n == null ? void 0 : n.type) !== "JSON" && (n == null ? void 0 : n.type) !== "BSON";
  }
  function ja({ converted_type: e, logical_type: t }) {
    return e === "UTF8" || e === "ENUM" || (t == null ? void 0 : t.type) === "STRING" || (t == null ? void 0 : t.type) === "ENUM";
  }
  function Qo(e, t, n) {
    let r = new Uint8Array(e.subarray(0, n));
    if (!t) return r;
    let i = r.length - 1;
    for (; i >= 0 && r[i] === 255; ) i--;
    if (i < 0) return;
    let o = r.slice(0, i + 1);
    return o[i] += 1, o;
  }
  function Ja(e, t, n) {
    let r = n;
    for (; r > 0 && (e[r] & 192) === 128; ) r--;
    if (!t) return new Uint8Array(e.subarray(0, r));
    let i;
    try {
      i = Ka.decode(e.subarray(0, r));
    } catch {
      return Qo(e, t, n);
    }
    let o = Array.from(i, (f) => {
      var _a3;
      return (_a3 = f.codePointAt(0)) != null ? _a3 : 0;
    }), s = new TextEncoder();
    for (let f = o.length - 1; f >= 0; f--) {
      for (r--; r > 0 && (e[r] & 192) === 128; ) r--;
      let c = o[f];
      if (c === 1114111) continue;
      let a = c === 55295 ? 57344 : c + 1, u = s.encode(String.fromCodePoint(a));
      if (r + u.length > n) continue;
      let l = new Uint8Array(r + u.length);
      return l.set(e.subarray(0, r)), l.set(u, r), l;
    }
  }
  function Po(e, t, n, r) {
    if (e == null || !Yo(t)) return;
    let i = e instanceof Uint8Array ? e : new TextEncoder().encode(e.toString());
    return vo(i, t, n, r) === i ? void 0 : false;
  }
  function ke(e, t, n, r = Do) {
    var _a3, _b, _c;
    if (e == null) return;
    let { type: i, converted_type: o } = t;
    if (i === "BOOLEAN") return new Uint8Array([e ? 1 : 0]);
    if (((_a3 = t.logical_type) == null ? void 0 : _a3.type) === "UUID" && (typeof e == "string" || e instanceof Uint8Array)) return Mo(e);
    if (o === "DECIMAL") {
      if (typeof e != "number" && typeof e != "bigint") throw new Error("DECIMAL must be a number or bigint");
      let s = 10 ** (t.scale || 0), f = typeof e == "bigint" ? e : BigInt(Math.round(e * s)), c = yr(t, f);
      if (c instanceof Uint8Array) return c;
      if (typeof c == "number") {
        let a = new ArrayBuffer(4);
        return new DataView(a).setInt32(0, c, true), new Uint8Array(a);
      }
      if (typeof c == "bigint") {
        let a = new ArrayBuffer(8);
        return new DataView(a).setBigInt64(0, c, true), new Uint8Array(a);
      }
    }
    if (((_b = t.logical_type) == null ? void 0 : _b.type) === "FLOAT16" && typeof e == "number") return qo(e);
    if (i === "BYTE_ARRAY" || i === "FIXED_LEN_BYTE_ARRAY") {
      let s = e instanceof Uint8Array ? e : new TextEncoder().encode(e.toString());
      return vo(s, t, n, r);
    }
    if (i === "FLOAT" && typeof e == "number") {
      let s = new ArrayBuffer(4);
      return new DataView(s).setFloat32(0, e, true), new Uint8Array(s);
    }
    if (i === "DOUBLE" && typeof e == "number") {
      let s = new ArrayBuffer(8);
      return new DataView(s).setFloat64(0, e, true), new Uint8Array(s);
    }
    if (i === "INT32" && typeof e == "number") {
      let s = new ArrayBuffer(4);
      return new DataView(s).setInt32(0, e, true), new Uint8Array(s);
    }
    if (i === "INT64" && (typeof e == "bigint" || typeof e == "number" && Number.isInteger(e))) {
      let s = new ArrayBuffer(8);
      return new DataView(s).setBigInt64(0, BigInt(e), true), new Uint8Array(s);
    }
    if (i === "INT32" && o === "DATE" && e instanceof Date) {
      let s = new ArrayBuffer(4);
      return new DataView(s).setInt32(0, Math.floor(e.getTime() / Fo), true), new Uint8Array(s);
    }
    if (i === "INT64" && o === "TIMESTAMP_MILLIS" && e instanceof Date) {
      let s = new ArrayBuffer(8);
      return new DataView(s).setBigInt64(0, BigInt(e.getTime()), true), new Uint8Array(s);
    }
    if (i === "INT64" && o === "TIMESTAMP_MICROS" && e instanceof Date) {
      let s = new ArrayBuffer(8);
      return new DataView(s).setBigInt64(0, BigInt(e.getTime() * 1e3), true), new Uint8Array(s);
    }
    if (i === "INT64" && ((_c = t.logical_type) == null ? void 0 : _c.type) === "TIMESTAMP" && e instanceof Date) {
      let s = BigInt(e.getTime()), { unit: f } = t.logical_type, c = s;
      f === "NANOS" ? c = s * /* @__PURE__ */ BigInt("1000000") : f === "MICROS" && (c = s * /* @__PURE__ */ BigInt("1000"));
      let a = new ArrayBuffer(8);
      return new DataView(a).setBigInt64(0, c, true), new Uint8Array(a);
    }
    throw new Error(`unsupported type for statistics: ${i} with value ${e}`);
  }
  function ko(e, t, n = Do) {
    var _a3, _b, _c, _d;
    return { field_1: ke(e.max, t, true, n), field_2: ke(e.min, t, false, n), field_3: e.null_count, field_4: e.distinct_count, field_5: ke(e.max_value, t, true, n), field_6: ke(e.min_value, t, false, n), field_7: (_b = e.is_max_value_exact) != null ? _b : Po((_a3 = e.max_value) != null ? _a3 : e.max, t, true, n), field_8: (_d = e.is_min_value_exact) != null ? _d : Po((_c = e.min_value) != null ? _c : e.min, t, false, n), field_9: e.nan_count };
  }
  function yr({ type: e, type_length: t }, n) {
    if (e === "INT32") return Number(n);
    if (e === "INT64") return n;
    if (e === "FIXED_LEN_BYTE_ARRAY" && !t) throw new Error("fixed length byte array type_length is required");
    if (!t && !n) return new Uint8Array();
    let r = [];
    for (; ; ) {
      let i = Number(n & /* @__PURE__ */ BigInt("0xff"));
      if (r.unshift(i), n >>= /* @__PURE__ */ BigInt("8"), t) {
        if (r.length >= t) break;
      } else {
        let o = i & 128;
        if (!o && n === /* @__PURE__ */ BigInt("0") || o && n === -/* @__PURE__ */ BigInt("1")) break;
      }
    }
    return new Uint8Array(r);
  }
  function qo(e) {
    if (e == null) return;
    if (typeof e != "number") throw new Error("parquet float16 expected number value");
    if (Number.isNaN(e)) return new Uint8Array([0, 126]);
    let t = e < 0 || Object.is(e, -0) ? 1 : 0, n = Math.abs(e);
    if (!isFinite(n)) return new Uint8Array([0, t << 7 | 124]);
    if (n === 0) return new Uint8Array([0, t << 7]);
    if (n >= 65520) return new Uint8Array([0, t << 7 | 124]);
    let r = -14;
    if (n >= 2 ** -14) {
      let a = new DataView(new ArrayBuffer(8));
      a.setFloat64(0, n), r = (a.getUint32(0) >>> 20 & 2047) - 1023;
    }
    let i = n / 2 ** (r - 10), o = Math.floor(i), s = i - o;
    (s > 0.5 || s === 0.5 && o % 2) && o++;
    let f = n < 2 ** -14 ? o : (r + 14) * 1024 + o, c = t << 15 | f;
    return new Uint8Array([c & 255, c >> 8]);
  }
  function* Wo({ writer: e, column: t, pageData: n }) {
    var _a3, _b, _c, _d, _e2, _f2;
    let { columnName: r, element: i, schemaPath: o, stats: s, pageSize: f, dictionarySize: c, encoding: a } = t, { type: u, type_length: l } = i;
    if (!u) throw new Error(`column ${r} cannot determine type`);
    let { values: d, definitionLevels: A, repetitionLevels: p, maxDefinitionLevel: m } = n, h = e.offset, y = 0, g = [], I = ((_a3 = i == null ? void 0 : i.logical_type) == null ? void 0 : _a3.type) === "GEOMETRY" || ((_b = i == null ? void 0 : i.logical_type) == null ? void 0 : _b.type) === "GEOGRAPHY", x = s && I ? xo(d) : void 0, B;
    if (t.bloomFilter) {
      let v = typeof t.bloomFilter == "object" ? t.bloomFilter : void 0, K = new nn(i, v);
      for (let $ of d) K.insert($);
      B = K.finalize();
    }
    let w, b = i.converted_type !== "UTF8", L = b ? xt(i, d) : d;
    if (u === "INT64") {
      let v = i.converted_type === "UINT_64" || ((_c = i.logical_type) == null ? void 0 : _c.type) === "INTEGER" && !i.logical_type.isSigned, K = v ? /* @__PURE__ */ BigInt("0") : -(/* @__PURE__ */ BigInt("2") ** /* @__PURE__ */ BigInt("63")), $ = v ? /* @__PURE__ */ BigInt("2") ** /* @__PURE__ */ BigInt("64") - /* @__PURE__ */ BigInt("1") : /* @__PURE__ */ BigInt("2") ** /* @__PURE__ */ BigInt("63") - /* @__PURE__ */ BigInt("1");
      for (let Q of L) if (Q != null && (Q < K || Q > $)) throw new RangeError(`parquet INT64 value out of range: ${Q}`);
    }
    let C = i.converted_type === "JSON" ? L : d, R = s ? Vo(C, i) : void 0, { dictionary: O, indexes: P } = Eo(L, u, l, a, c, m === 0), S, _, U = u;
    if (O && P) {
      _ = P, U = "INT32", S = "RLE_DICTIONARY", w = BigInt(e.offset);
      let v = b ? O : xt(i, O);
      y += Bo(e, t, v), g.push("PLAIN");
    } else _ = b ? L : xt(i, d), S = a && a !== "RLE_DICTIONARY" ? a : u === "BOOLEAN" && d.length > 16 ? "RLE" : "PLAIN";
    g.push(S);
    let F = Xa(_, U, l, f, p), Y = F.length > 1, H = t.columnIndex === "always", D = t.columnIndex && (Y || H) ? { null_pages: [], min_values: [], max_values: [], boundary_order: "UNORDERED", null_counts: [], nan_counts: zo(i) ? [] : void 0 } : void 0, k = t.offsetIndex && (Y || t.offsetIndex === "always" || H) ? { page_locations: [] } : void 0, fe = BigInt(e.offset), te = /* @__PURE__ */ BigInt("0"), le = 0, N, J, ee = true, X = true;
    for (let { start: v, end: K } of F) {
      v > 0 && (yield);
      let $ = e.offset, Q = { values: _.slice(v, K), definitionLevels: A.slice(v, K), repetitionLevels: p.slice(v, K), maxDefinitionLevel: m };
      if (y += wo({ writer: e, column: t, encoding: S, pageData: Q }), D) {
        let ae = C.slice(v, K), { min_value: Oe, max_value: ue, null_count: Pe = /* @__PURE__ */ BigInt("0"), nan_count: re } = Vo(ae, i), he = Pe === BigInt(K - v), ge = ke(Oe, i, false, t.statisticsTruncateLength), Le = ke(ue, i, true, t.statisticsTruncateLength);
        if (!he && (!ge || !Le)) D = void 0;
        else {
          if (D.null_pages.push(he), D.min_values.push(ge != null ? ge : new Uint8Array()), D.max_values.push(Le != null ? Le : new Uint8Array()), (_d = D.null_counts) == null ? void 0 : _d.push(Pe), re !== void 0 && ((_e2 = D.nan_counts) == null ? void 0 : _e2.push(re)), N !== void 0 && Oe !== void 0) {
            let me = dn(N, Oe);
            me > 0 && (ee = false), me < 0 && (X = false);
          }
          if (J !== void 0 && ue !== void 0) {
            let me = dn(J, ue);
            me > 0 && (ee = false), me < 0 && (X = false);
          }
          N = Oe, J = ue;
        }
      }
      if (k) {
        if (p.length) for (let ae = le + 1; ae <= v; ae++) p[ae] === 0 && te++;
        else te = BigInt(v);
        k.page_locations.push({ offset: BigInt($), compressed_page_size: e.offset - $, first_row_index: te });
      }
      le = v;
    }
    D && (ee ? D.boundary_order = "ASCENDING" : X && (D.boundary_order = "DESCENDING"));
    let ne;
    return s && (ne = [], w !== void 0 && ne.push({ page_type: "DICTIONARY_PAGE", encoding: "PLAIN", count: 1 }), ne.push({ page_type: "DATA_PAGE_V2", encoding: S, count: F.length })), { chunk: { meta_data: { type: u, encodings: g, path_in_schema: o.slice(1).map((v) => v.name), codec: (_f2 = t.codec) != null ? _f2 : "UNCOMPRESSED", num_values: BigInt(d.length), total_compressed_size: BigInt(e.offset - h), total_uncompressed_size: BigInt(y), data_page_offset: fe, dictionary_page_offset: w, statistics: R, encoding_stats: ne, geospatial_statistics: x }, file_offset: BigInt(h) }, columnIndex: D, offsetIndex: k, bloomFilter: B };
  }
  function Xa(e, t, n, r, i = []) {
    if (!r || !e.length) return [{ start: 0, end: e.length }];
    let o = [], s = 0, f = 0;
    for (let c = 0; c < e.length; c++) {
      let a = ln(e[c], t, n);
      f += a;
      let u = !i.length || i[c] === 0;
      f >= r && c > s && u && (o.push({ start: s, end: c }), s = c, f = a);
    }
    return s < e.length && o.push({ start: s, end: e.length }), o;
  }
  function Vo(e, t) {
    let n, r, i = /* @__PURE__ */ BigInt("0"), o = zo(t) ? /* @__PURE__ */ BigInt("0") : void 0;
    for (let s of e) {
      if (s == null) {
        i++;
        continue;
      }
      let f = $a(s, t);
      if (!(typeof f == "object" && !(f instanceof Uint8Array))) {
        if (typeof f == "number" && Number.isNaN(f)) {
          o !== void 0 && o++;
          continue;
        }
        (n === void 0 || dn(f, n) < 0) && (n = f), (r === void 0 || dn(f, r) > 0) && (r = f);
      }
    }
    return n === 0 && (n = -0), r === 0 && (r = 0), { min_value: n, max_value: r, null_count: i, nan_count: o };
  }
  function zo({ type: e, logical_type: t }) {
    return e === "FLOAT" || e === "DOUBLE" || (t == null ? void 0 : t.type) === "FLOAT16";
  }
  function $a(e, t) {
    return t.converted_type === "DECIMAL" && typeof e == "number" ? BigInt(Math.round(e * 10 ** (t.scale || 0))) : e instanceof Date && (t.type === "INT32" || t.type === "INT64") ? xt(t, [e])[0] : e;
  }
  function dn(e, t) {
    if (e instanceof Uint8Array && t instanceof Uint8Array) {
      let n = Math.min(e.length, t.length);
      for (let r = 0; r < n; r += 1) if (e[r] !== t[r]) return e[r] - t[r];
      return e.length - t.length;
    }
    return typeof e == "string" && typeof t == "string" ? ec(e, t) : e < t ? -1 : e > t ? 1 : 0;
  }
  function ec(e, t) {
    if (e === t) return 0;
    let n = Math.min(e.length, t.length), r = 0;
    for (; r < n && e.charCodeAt(r) === t.charCodeAt(r); ) r++;
    if (r > 0) {
      let i = e.charCodeAt(r - 1);
      i >= 55296 && i <= 56319 && r--;
    }
    for (; r < e.length && r < t.length; ) {
      let i = Go(e, r), o = Go(t, r);
      if (i !== o) return i - o;
      r += i > 65535 ? 2 : 1;
    }
    return e.length - t.length;
  }
  function Go(e, t) {
    var _a3;
    let n = (_a3 = e.codePointAt(t)) != null ? _a3 : 65533;
    return n >= 55296 && n <= 57343 ? 65533 : n;
  }
  function Ho(e, t) {
    let n = e.map((l) => l.element);
    if (e.length < 2) throw new Error("parquet schema path must include column");
    let r = [], i = [], o = Ue(e);
    if (e.length === 2 && o === 0) return { values: t, definitionLevels: r, repetitionLevels: i, maxDefinitionLevel: o };
    if (e.length === 2 && o === 1) {
      let l = new Array(t.length);
      for (let d = 0; d < t.length; d++) l[d] = t[d] === null || t[d] === void 0 ? 0 : 1;
      return { values: t, definitionLevels: l, repetitionLevels: i, maxDefinitionLevel: o };
    }
    let s = new Array(e.length), f = 0;
    for (let l = 0; l < e.length; l++) s[l] = f, n[l].repetition_type === "REPEATED" && f++;
    let c = [];
    for (let l of t) a(1, l, 0, 0, false);
    return { values: c, definitionLevels: r, repetitionLevels: i, maxDefinitionLevel: o };
    function a(l, d, A, p, m) {
      let h = n[l], y = h.repetition_type || "REQUIRED";
      if (l === e.length - 1) {
        if (d == null) {
          if (y === "REQUIRED" && !m) throw new Error("parquet required value is undefined");
          r.push(A);
        } else r.push(y === "REQUIRED" ? A : A + 1);
        i.push(p), c.push(d);
        return;
      }
      if (y === "REPEATED") {
        if (d == null) {
          if (!m) throw new Error("parquet required value is undefined");
          a(l + 1, void 0, A, p, true);
          return;
        }
        if (!Array.isArray(d)) throw new Error(`parquet repeated field ${h.name} must be an array`);
        if (!d.length) {
          a(l + 1, void 0, A, p, true);
          return;
        }
        let g = Ve(e[l - 1]), I = n[l + 1];
        for (let x = 0; x < d.length; x++) {
          let B = d[x];
          g && B && typeof B == "object" && I && (B = B[I.name]);
          let w = x === 0 ? p : s[l] + 1;
          a(l + 1, B, A + 1, w, false);
        }
        return;
      }
      if (y === "OPTIONAL") {
        if (d == null) a(l + 1, void 0, A, p, true);
        else {
          let g = u(l, d), I = g == null, x = it(e[l]) || Ve(e[l]), w = h.num_children && !h.type && !x || !I ? A + 1 : A;
          a(l + 1, g, w, p, I);
        }
        return;
      }
      if (d == null) {
        if (!m) throw new Error("parquet required value is undefined");
        a(l + 1, void 0, A, p, true);
      } else a(l + 1, u(l, d), A, p, false);
    }
    function u(l, d) {
      if (d == null) return;
      let A = n[l + 1];
      if (A) {
        if (it(e[l])) return d;
        if (Ve(e[l])) return tc(d, n[l]);
        if (typeof d == "object" && !Array.isArray(d)) return d[A.name];
        throw new Error(`parquet expected struct, got ${d}`);
      }
    }
  }
  function tc(e, t) {
    if (e instanceof Map) return Array.from(e.entries(), ([n, r]) => ({ key: n, value: r }));
    if (Array.isArray(e)) return e.map((n) => {
      if (n && typeof n == "object" && "key" in n && "value" in n) return n;
      if (Array.isArray(n) && n.length === 2) return { key: n[0], value: n[1] };
      throw new Error("parquet map entry must provide key and value");
    });
    if (typeof e == "object") return Object.entries(e).map(([n, r]) => ({ key: n, value: r }));
    throw new Error(`parquet map field ${t.name} must be Map, array, or object`);
  }
  function Zo(e, t) {
    for (let { chunk: n, columnIndex: r } of t) nc(e, n, r);
    for (let { chunk: n, offsetIndex: r } of t) rc(e, n, r);
  }
  function nc(e, t, n) {
    if (!n || n.min_values.length === 0) return;
    let r = e.offset;
    be(e, { field_1: n.null_pages, field_2: n.min_values, field_3: n.max_values, field_4: _t.indexOf(n.boundary_order), field_5: n.null_counts, field_8: n.nan_counts }), t.column_index_offset = BigInt(r), t.column_index_length = e.offset - r;
  }
  function rc(e, t, n) {
    if (!n || n.page_locations.length === 0) return;
    let r = e.offset;
    be(e, { field_1: n.page_locations.map((i) => ({ field_1: i.offset, field_2: i.compressed_page_size, field_3: i.first_row_index })) }), t.offset_index_offset = BigInt(r), t.offset_index_length = e.offset - r;
  }
  function jo(e, t, n) {
    let r = cn(t.schema), i = { field_1: t.version, field_2: t.schema.map((c) => ({ field_1: c.type && qe.indexOf(c.type), field_2: c.type_length, field_3: c.repetition_type && Ut.indexOf(c.repetition_type), field_4: c.name, field_5: c.num_children, field_6: c.converted_type && Ct.indexOf(c.converted_type), field_7: c.scale, field_8: c.precision, field_9: c.field_id, field_10: ac(c.logical_type) })), field_3: t.num_rows, field_4: t.row_groups.map((c) => ({ field_1: c.columns.map((a) => ({ field_1: a.file_path, field_2: a.file_offset, field_3: a.meta_data && { field_1: qe.indexOf(a.meta_data.type), field_2: a.meta_data.encodings.map((u) => Z.indexOf(u)), field_3: a.meta_data.path_in_schema, field_4: St.indexOf(a.meta_data.codec), field_5: a.meta_data.num_values, field_6: a.meta_data.total_uncompressed_size, field_7: a.meta_data.total_compressed_size, field_8: a.meta_data.key_value_metadata && a.meta_data.key_value_metadata.map((u) => ({ field_1: u.key, field_2: u.value })), field_9: a.meta_data.data_page_offset, field_10: a.meta_data.index_page_offset, field_11: a.meta_data.dictionary_page_offset, field_12: a.meta_data.statistics && ko(a.meta_data.statistics, f(a.meta_data.path_in_schema), n), field_13: a.meta_data.encoding_stats && a.meta_data.encoding_stats.map((u) => ({ field_1: Te.indexOf(u.page_type), field_2: Z.indexOf(u.encoding), field_3: u.count })), field_14: a.meta_data.bloom_filter_offset, field_15: a.meta_data.bloom_filter_length, field_16: a.meta_data.size_statistics && { field_1: a.meta_data.size_statistics.unencoded_byte_array_data_bytes, field_2: a.meta_data.size_statistics.repetition_level_histogram, field_3: a.meta_data.size_statistics.definition_level_histogram }, field_17: a.meta_data.geospatial_statistics && { field_1: a.meta_data.geospatial_statistics.bbox && fc(a.meta_data.geospatial_statistics.bbox), field_2: a.meta_data.geospatial_statistics.geospatial_types } }, field_4: a.offset_index_offset, field_5: a.offset_index_length, field_6: a.column_index_offset, field_7: a.column_index_length, field_9: a.encrypted_column_metadata })), field_2: c.total_byte_size, field_3: c.num_rows, field_4: c.sorting_columns && c.sorting_columns.map((a) => ({ field_1: a.column_idx, field_2: a.descending, field_3: a.nulls_first })), field_5: c.file_offset, field_6: c.total_compressed_size })), field_5: t.key_value_metadata && t.key_value_metadata.map((c) => ({ field_1: c.key, field_2: c.value })), field_6: t.created_by, field_7: t.schema.filter((c) => c.type).map(() => ({ field_1: {} })) }, o = e.offset;
    be(e, i);
    let s = e.offset - o;
    e.appendUint32(s);
    function f(c) {
      let a = r(c);
      return a[a.length - 1].element;
    }
  }
  function fc(e) {
    return new nt([[1, 7, e.xmin], [2, 7, e.xmax], [3, 7, e.ymin], [4, 7, e.ymax], [5, 7, e.zmin], [6, 7, e.zmax], [7, 7, e.mmin], [8, 7, e.mmax]]);
  }
  function ac(e) {
    if (e) {
      if (e.type === "STRING") return { field_1: {} };
      if (e.type === "MAP") return { field_2: {} };
      if (e.type === "LIST") return { field_3: {} };
      if (e.type === "ENUM") return { field_4: {} };
      if (e.type === "DECIMAL") return { field_5: { field_1: e.scale, field_2: e.precision } };
      if (e.type === "DATE") return { field_6: {} };
      if (e.type === "TIME") return { field_7: { field_1: e.isAdjustedToUTC, field_2: Ko(e.unit) } };
      if (e.type === "TIMESTAMP") return { field_8: { field_1: e.isAdjustedToUTC, field_2: Ko(e.unit) } };
      if (e.type === "INTEGER") return { field_10: new nt([[1, 3, e.bitWidth], [2, e.isSigned ? 1 : 2, e.isSigned]]) };
      if (e.type === "NULL") return { field_11: {} };
      if (e.type === "JSON") return { field_12: {} };
      if (e.type === "BSON") return { field_13: {} };
      if (e.type === "UUID") return { field_14: {} };
      if (e.type === "FLOAT16") return { field_15: {} };
      if (e.type === "VARIANT") return { field_16: {} };
      if (e.type === "GEOMETRY") return { field_17: { field_1: e.crs } };
      if (e.type === "GEOGRAPHY") return { field_18: { field_1: e.crs, field_2: e.algorithm && Rt.indexOf(e.algorithm) } };
      if (e.type === "FILE") return { field_19: {} };
    }
  }
  function Ko(e) {
    return e === "NANOS" ? { field_3: {} } : e === "MICROS" ? { field_2: {} } : { field_1: {} };
  }
  var ts = 14, Jo = 65535, Xo = new Array(ts + 1);
  function ns(e) {
    let t = new z();
    return t.appendVarInt(e.length), lc(t, e), t.getBytes();
  }
  function bt(e, t) {
    return Math.imul(e, 506832829) >>> t;
  }
  function Lt(e, t) {
    return e[t] + (e[t + 1] << 8) + (e[t + 2] << 16) + (e[t + 3] << 24);
  }
  function $o(e, t, n) {
    return e[t] === e[n] && e[t + 1] === e[n + 1] && e[t + 2] === e[n + 2] && e[t + 3] === e[n + 3];
  }
  function es(e, t, n, r) {
    if (r <= 60) e.appendUint8(r - 1 << 2);
    else {
      let i = r - 1, o = i < 256 ? 1 : i < 65536 ? 2 : i < 16777216 ? 3 : 4;
      e.appendUint8(59 + o << 2);
      for (let s = 0; s < o; s++) e.appendUint8(i >>> s * 8);
    }
    e.appendBytes(t.subarray(n, n + r));
  }
  function wr(e, t, n) {
    n < 12 && t < 2048 ? (e.appendUint8(1 + (n - 4 << 2) + (t >>> 8 << 5)), e.appendUint8(t & 255)) : (e.appendUint8(2 + (n - 1 << 2)), e.appendUint8(t & 255), e.appendUint8(t >>> 8));
  }
  function cc(e, t, n) {
    for (; n >= 68; ) wr(e, t, 64), n -= 64;
    n > 64 && (wr(e, t, 60), n -= 60), wr(e, t, n);
  }
  function lc(e, t) {
    var _a3;
    let n = t.length, r = 1;
    for (; 1 << r <= n && r <= ts; ) r++;
    r--;
    let i = 32 - r;
    (_a3 = Xo[r]) != null ? _a3 : Xo[r] = new Uint32Array(1 << r);
    let o = Xo[r];
    o.fill(0);
    let s = n, f, c = 0, a = 0, u, l, d, A, p, m, h, y, g, I, x, B = true, w = 15;
    if (n >= w) for (f = s - w, c++, l = bt(Lt(t, c), i); B; ) {
      p = 32, d = c;
      do {
        if (c = d, u = l, m = p >>> 5, p++, d = c + m, c > f) {
          B = false;
          break;
        }
        l = bt(Lt(t, d), i), A = o[u], o[u] = c;
      } while (c - A > Jo || !$o(t, c, A));
      if (!B) break;
      es(e, t, a, c - a);
      do {
        for (h = c, y = 4; c + y < s && t[c + y] === t[A + y]; ) y++;
        if (c += y, g = h - A, cc(e, g, y), a = c, c >= f) {
          B = false;
          break;
        }
        I = bt(Lt(t, c - 1), i), o[I] = c - 1, x = bt(Lt(t, c), i), A = o[x], o[x] = c;
      } while (c - A <= Jo && $o(t, c, A));
      if (!B) break;
      c++, l = bt(Lt(t, c), i);
    }
    a < s && es(e, t, a, s - a);
  }
  var pn = class {
    constructor({ writer: t, schema: n, codec: r = "SNAPPY", compressors: i, statistics: o = true, statisticsTruncateLength: s, columnIndex: f = false, offsetIndex: c = true, kvMetadata: a, createdBy: u = "hyparquet" }) {
      if (s !== void 0 && s !== 1 / 0 && !(Number.isInteger(s) && s > 0)) throw new Error("statisticsTruncateLength must be a positive integer or Infinity");
      this.writer = t, this.schema = n, this.codec = r, this.compressors = { SNAPPY: ns, ...i }, this.statistics = o, this.statisticsTruncateLength = s, this.columnIndex = f, this.offsetIndex = c, this.kvMetadata = a, this.createdBy = u, this.row_groups = [], this.num_rows = /* @__PURE__ */ BigInt("0"), this.pendingIndexes = [], this.writer.appendUint32(827474256);
    }
    write(t) {
      var _a3, _b;
      let n = this.writeSteps(t);
      for (; !n.next().done; ) {
        let r = (_b = (_a3 = this.writer).flush) == null ? void 0 : _b.call(_a3);
        if (r) return Promise.resolve(r).then(async () => {
          var _a4, _b2;
          for (; !n.next().done; ) {
            let i = (_b2 = (_a4 = this.writer).flush) == null ? void 0 : _b2.call(_a4);
            i && await i;
          }
        });
      }
    }
    *writeSteps({ columnData: t, rowGroupSize: n = [1e3, 1e5], pageSize: r = 1048576, dictionarySize: i }) {
      var _a3, _b, _c, _d, _e2;
      for (let { codec: f = this.codec } of t) if (f !== "UNCOMPRESSED" && !this.compressors[f]) throw new Error(`parquet no compressor for codec ${f}`);
      let o = ((_b = (_a3 = t[0]) == null ? void 0 : _a3.data) == null ? void 0 : _b.length) || 0, s = cn(this.schema);
      for (let { groupStartIndex: f, groupSize: c } of dc({ columnDataRows: o, rowGroupSize: n })) {
        let a = this.writer.offset, u = [];
        for (let d = 0; d < t.length; d++) {
          d > 0 && (yield);
          let { name: A, data: p, encoding: m, codec: h = this.codec, columnIndex: y = this.columnIndex, offsetIndex: g = this.offsetIndex, shredding: I, bloomFilter: x, statistics: B = this.statistics } = t[d];
          if (y && !g) throw new Error("parquet ColumnIndex cannot be present without OffsetIndex");
          if (p.length !== o) throw new Error("parquet columns must have the same length");
          let w = p.slice(f, f + c), b = s([A]), L = pc(b), C = (_c = b.at(-1)) == null ? void 0 : _c.element, R = I && I !== true ? I : void 0, O = ((_d = C == null ? void 0 : C.logical_type) == null ? void 0 : _d.type) === "VARIANT", P = (C == null ? void 0 : C.repetition_type) === "REQUIRED", S = O ? Ao(Array.from(w), R, { name: A, required: P }) : w;
          for (let [_, U] of L.entries()) {
            _ > 0 && (yield);
            let F = U.map((k) => k.element), Y = { columnName: F.slice(1).map((k) => k.name).join("."), element: F[F.length - 1], schemaPath: F, codec: h, compressors: this.compressors, stats: B, statisticsTruncateLength: this.statisticsTruncateLength, pageSize: r, dictionarySize: i, columnIndex: y, offsetIndex: g, encoding: m, bloomFilter: x }, H = Ho(U, S), D = yield* Wo({ writer: this.writer, column: Y, pageData: H });
            u.push(D.chunk), this.pendingIndexes.push(D);
          }
        }
        let l = /* @__PURE__ */ BigInt("0");
        for (let { meta_data: d } of u) l += (_e2 = d == null ? void 0 : d.total_uncompressed_size) != null ? _e2 : /* @__PURE__ */ BigInt("0");
        this.num_rows += BigInt(c), this.row_groups.push({ columns: u, total_byte_size: l, num_rows: BigInt(c), total_compressed_size: BigInt(this.writer.offset - a) }), yield;
      }
    }
    finish() {
      Zo(this.writer, this.pendingIndexes), $i(this.writer, this.pendingIndexes);
      let t = { version: 2, created_by: this.createdBy, schema: this.schema, num_rows: this.num_rows, row_groups: this.row_groups, metadata_length: 0, key_value_metadata: this.kvMetadata };
      return delete t.metadata_length, jo(this.writer, t, this.statisticsTruncateLength), this.writer.appendUint32(827474256), this.writer.finish();
    }
  };
  function uc(e, t) {
    return Array.isArray(e) ? e[Math.min(t, e.length - 1)] : e;
  }
  function dc({ columnDataRows: e, rowGroupSize: t }) {
    if (Array.isArray(t) && !t.length) throw new Error("rowGroupSize array cannot be empty");
    let n = [], r = 0, i = 0;
    for (; i < e; ) {
      let o = uc(t, r);
      n.push({ groupStartIndex: i, groupSize: Math.min(o, e - i) }), i += o, r++;
    }
    return n;
  }
  function pc(e) {
    let t = [];
    return n(e), t;
    function n(r) {
      let i = r[r.length - 1];
      if (!i.children.length) {
        t.push(r);
        return;
      }
      for (let o of i.children) n([...r, o]);
    }
  }
  function rs({ writer: e, columnData: t, schema: n, codec: r = "SNAPPY", compressors: i, statistics: o = true, statisticsTruncateLength: s, columnIndex: f, offsetIndex: c, rowGroupSize: a = [1e3, 1e5], kvMetadata: u, createdBy: l, pageSize: d = 1048576, dictionarySize: A }) {
    if (t = t.map((h) => {
      if (h.shredding === true && h.type === "VARIANT") {
        let y = ho(Array.from(h.data));
        return y ? { ...h, shredding: y } : { ...h, shredding: void 0 };
      }
      if (h.shredding !== void 0 && h.shredding !== true && h.type === "VARIANT") {
        let y = Re(h.shredding);
        return y ? { ...h, shredding: y } : { ...h, shredding: void 0 };
      }
      return h;
    }), !n) n = go({ columnData: t });
    else if (t.some(({ type: h }) => h)) throw new Error("cannot provide both schema and columnData type");
    let p = new pn({ writer: e, schema: n, codec: r, compressors: i, statistics: o, statisticsTruncateLength: s, columnIndex: f, offsetIndex: c, kvMetadata: u, createdBy: l }), m = p.write({ columnData: t, rowGroupSize: a, pageSize: d, dictionarySize: A });
    return m ? m.then(() => p.finish()) : p.finish();
  }
  function Ir(e) {
    let t = new z();
    return rs({ ...e, writer: t }), t.getBuffer();
  }
  window.HYPARQUET = { parquetRead: Ht, parquetReadObjects: Yn, parquetMetadata: ot, compressors: ir, parquetWriteBuffer: Ir };
})();
var INOUT_ERRORS = (function() {
  "use strict";
  var DEFINITIONS = {
    INOUT_E001: {
      code: "INOUT_E001",
      name: "EMPTY_INPUT",
      message: "The input contains no data rows.",
      remedy: "Provide at least one row of data. For JSON input, pass a non-empty array or an object."
    },
    INOUT_E002: {
      code: "INOUT_E002",
      name: "NO_COLUMNS",
      message: "No columns could be determined from the input.",
      remedy: "Make sure the input has at least one field: a header row (CSV/TSV), keys on the objects (JSON), or a non-empty columns array (table)."
    },
    INOUT_E003: {
      code: "INOUT_E003",
      name: "NO_ROWS",
      message: "The table has columns but no data rows to write.",
      remedy: "Add at least one data row before writing. An empty Parquet file with only a schema is not produced."
    },
    INOUT_E004: {
      code: "INOUT_E004",
      name: "INVALID_JSON",
      message: "The input could not be parsed as JSON.",
      remedy: "Check the JSON syntax (the parser message in the error detail points at the problem). If the input is CSV or TSV, use tableFromCsv / tableFromTsv instead."
    },
    INOUT_E005: {
      code: "INOUT_E005",
      name: "UNSUPPORTED_JSON_SHAPE",
      message: "The top-level JSON value must be an array or an object.",
      remedy: 'Wrap a single value in an array or an object, e.g. [{"value": 1}] or [["value"], [1]].'
    },
    INOUT_E006: {
      code: "INOUT_E006",
      name: "MIXED_TYPES",
      message: "A column mixes numeric and string values, so a single Parquet type cannot be chosen for it.",
      remedy: 'Split the column, or make every non-empty value in the column the same kind (all numbers, or all strings). Zero-padded codes such as "06" count as strings by design.'
    },
    INOUT_E007: {
      code: "INOUT_E007",
      name: "DUPLICATE_COLUMN_NAME",
      message: "Two or more columns share the same name.",
      remedy: "Rename the columns so every name is unique before writing. Same-named columns collapse into one on read-back, which would silently drop the other columns' values."
    },
    INOUT_E008: {
      code: "INOUT_E008",
      name: "EMPTY_COLUMN_NAME",
      message: "A column name is empty or not a string.",
      remedy: `Give every column a non-empty string name before writing. (When importing CSV/TSV/JSON this never happens: empty names are auto-named "Column N" and the rename is reported in the table's notes.)`
    },
    INOUT_E009: {
      code: "INOUT_E009",
      name: "INVALID_PARQUET",
      message: "The input could not be read as a Parquet file.",
      remedy: `Check that the input is a complete, uncorrupted Parquet file: it starts and ends with the magic bytes "PAR1", and truncated or partially downloaded files cannot be read. The reader's original message is kept in the error detail.`
    },
    INOUT_E010: {
      code: "INOUT_E010",
      name: "ENGINE_NOT_LOADED",
      message: "The Parquet engine (hyparquet bundle) is not loaded.",
      remedy: "In the browser, load lib/vendor/hyparquet-bundle.js before lib/index.js. In Node, require lib/index.js (it loads the bundle itself); do not copy index.js away from the vendor/ folder."
    },
    INOUT_E011: {
      code: "INOUT_E011",
      name: "CORE_NOT_LOADED",
      message: "The conversion core (inout-core.js) is not loaded.",
      remedy: "In the browser, load lib/inout-core.js before lib/index.js. In Node, require lib/index.js (it loads the core itself); keep inout-core.js next to index.js."
    },
    INOUT_E012: {
      code: "INOUT_E012",
      name: "PARQUET_WRITE_FAILED",
      message: "The Parquet writer failed to produce a file.",
      remedy: "The writer's original message is kept in the error detail. Check that cell values match the inferred column types (see INOUT_E014) and that the table is well-formed (see INOUT_E013)."
    },
    INOUT_E013: {
      code: "INOUT_E013",
      name: "INVALID_TABLE",
      message: "The table argument is malformed: expected { columns: string[], rows: string[][] }.",
      remedy: "Pass a table produced by tableFromCsv / tableFromTsv / tableFromJson / readParquet, or build one with a columns array of names and a rows array of string arrays."
    },
    INOUT_E014: {
      code: "INOUT_E014",
      name: "INVALID_VALUE",
      message: "A cell value cannot be converted to its column's inferred type.",
      remedy: "Check the value named in the error detail: for an integer column it must be an integer literal within the 64-bit range."
    },
    INOUT_E015: {
      code: "INOUT_E015",
      name: "INVALID_TEXT_INPUT",
      message: "The input must be text (a string).",
      remedy: "Read the file as text and pass the string. To read Parquet bytes, use readParquet instead."
    },
    INOUT_E016: {
      code: "INOUT_E016",
      name: "INVALID_TYPE_OVERRIDE",
      message: "A columnTypes override names an unknown column or an unsupported type.",
      remedy: `Use the table's exact column names, and one of: "string", "int32", "int64", "double". Example: writeParquet(table, { columnTypes: { municipality_code: "string" } }).`
    },
    INOUT_E017: {
      code: "INOUT_E017",
      name: "DECODE_FAILED",
      message: "The bytes could not be decoded as text with the requested encoding.",
      remedy: 'Pass a supported encoding name such as "utf-8", "shift_jis" (Windows-31J / CP932) or "euc-jp", or use "auto" to detect UTF-8 and fall back to Shift_JIS.'
    },
    INOUT_E018: {
      code: "INOUT_E018",
      name: "INVALID_XLSX",
      message: "The input is not a readable .xlsx workbook.",
      remedy: "Pass the bytes of an Excel .xlsx file (not .xls, not a password-protected file, not a renamed CSV). Re-save the workbook as .xlsx from Excel or Google Sheets and try again."
    },
    INOUT_E019: {
      code: "INOUT_E019",
      name: "SHEET_NOT_FOUND",
      message: "The requested sheet does not exist in the workbook.",
      remedy: "Use a sheet name exactly as it appears in the workbook, or a 1-based sheet number. The error detail lists the sheets that exist."
    },
    INOUT_E020: {
      code: "INOUT_E020",
      name: "UNSUPPORTED_FILE_TYPE",
      message: "The file type is not supported for this conversion.",
      remedy: "Supported inputs are .csv, .tsv, .json, .xlsx and .parquet. Legacy .xls files must be re-saved as .xlsx first."
    },
    INOUT_E021: {
      code: "INOUT_E021",
      name: "OUTPUT_COLLISION",
      message: "Two inputs would be written to the same output file.",
      remedy: "Rename one of the inputs, or write to separate folders with -o. For workbooks with several sheets use --all-sheets, which adds the sheet name to the file name."
    }
  };
  function InoutError(code, detail) {
    if (!(this instanceof InoutError)) return new InoutError(code, detail);
    var def = DEFINITIONS[code];
    this.name = "InoutError";
    this.code = code;
    this.message = "[" + code + "] " + (detail || def && def.message || "Unknown error");
    this.remedy = def ? def.remedy : "";
    if (Error.captureStackTrace) Error.captureStackTrace(this, InoutError);
  }
  InoutError.prototype = Object.create(Error.prototype);
  InoutError.prototype.constructor = InoutError;
  function lookup(code) {
    return DEFINITIONS[code] || null;
  }
  return {
    definitions: DEFINITIONS,
    InoutError,
    create: function(code, detail) {
      return new InoutError(code, detail);
    },
    lookup
  };
})();
if (typeof module !== "undefined" && module.exports) {
  module.exports = INOUT_ERRORS;
}
if (typeof window !== "undefined") {
  window.INOUT_ERRORS = INOUT_ERRORS;
}
var INOUT_CORE = (function() {
  "use strict";
  var ERRORS = null;
  if (typeof module !== "undefined" && module.exports) {
    try {
      ERRORS = require("./errors.js");
    } catch (e) {
      ERRORS = null;
    }
  }
  if (!ERRORS && typeof INOUT_ERRORS !== "undefined") ERRORS = INOUT_ERRORS;
  function fail(code, detail) {
    if (ERRORS) throw ERRORS.create(code, detail);
    var err = new Error("[" + code + "] " + detail);
    err.name = "InoutError";
    err.code = code;
    throw err;
  }
  function validateColumnNames(columns) {
    var seen = {};
    columns.forEach(function(n, j) {
      if (typeof n !== "string" || n === "") {
        fail("INOUT_E008", "Column name at index " + j + " is " + (n === "" ? "empty" : "not a string (" + typeof n + ")") + "; every column needs a non-empty string name");
      }
      if (Object.prototype.hasOwnProperty.call(seen, n)) {
        fail("INOUT_E007", 'Column name "' + n + '" is used more than once (indexes ' + seen[n] + " and " + j + "); same-named columns collapse into one on read-back and the other columns' values would be lost");
      }
      seen[n] = j;
    });
  }
  var INT_RE = /^[+-]?\d+$/;
  var NUM_RE = /^[+-]?(\d+\.\d*|\.\d+|\d+)([eE][+-]?\d+)?$/;
  var INT32_MIN = -2147483648, INT32_MAX = 2147483647;
  var SAFE_MAX = /* @__PURE__ */ BigInt("9007199254740991");
  function fmtVal(v) {
    if (v === null || v === void 0) return "";
    if (typeof v === "bigint") return v.toString();
    if (typeof v === "boolean") return v ? "true" : "false";
    if (v instanceof Date) return v.toISOString();
    if (typeof v === "object") {
      try {
        return JSON.stringify(v);
      } catch (e) {
        return String(v);
      }
    }
    return String(v);
  }
  function parseCsv(text) {
    if (typeof text !== "string") {
      fail("INOUT_E015", "CSV input must be text (a string), got " + (text === null ? "null" : typeof text));
    }
    if (text.charCodeAt(0) === 65279) text = text.slice(1);
    var rows = [], row = [], field = "", inQ = false, i, c;
    for (i = 0; i < text.length; i++) {
      c = text[i];
      if (inQ) {
        if (c === '"') {
          if (text[i + 1] === '"') {
            field += '"';
            i++;
          } else inQ = false;
        } else field += c;
      } else if (c === '"' && field === "") {
        inQ = true;
      } else if (c === ",") {
        row.push(field);
        field = "";
      } else if (c === "\n") {
        row.push(field);
        field = "";
        rows.push(row);
        row = [];
      } else if (c === "\r") {
        if (text[i + 1] !== "\n") {
          row.push(field);
          field = "";
          rows.push(row);
          row = [];
        }
      } else field += c;
    }
    if (field !== "" || row.length) {
      row.push(field);
      rows.push(row);
    }
    while (rows.length && rows[rows.length - 1].length === 1 && rows[rows.length - 1][0] === "") rows.pop();
    return rows;
  }
  function parseTsv(text) {
    if (typeof text !== "string") {
      fail("INOUT_E015", "TSV input must be text (a string), got " + (text === null ? "null" : typeof text));
    }
    if (text.charCodeAt(0) === 65279) text = text.slice(1);
    var lines = text.split(/\r\n|\r|\n/);
    while (lines.length && lines[lines.length - 1] === "") lines.pop();
    return lines.map(function(l) {
      return l.split("	");
    });
  }
  function dedupeNames(names) {
    var seen = {}, notes = [], out = [];
    names.forEach(function(n, i) {
      var base = n === null || n === void 0 || String(n) === "" ? "Column " + (i + 1) : String(n);
      var name = base, k = 2;
      while (seen[name]) {
        name = base + "_" + k;
        k++;
      }
      if (name !== base) notes.push('Column name "' + base + '" was duplicated; renamed to "' + name + '"');
      seen[name] = true;
      out.push(name);
    });
    return { names: out, notes };
  }
  function gridToTable(grid, hasHeader) {
    if (!grid.length) {
      fail("INOUT_E001", "Data is empty: the input contained no rows at all");
    }
    var width = 0;
    grid.forEach(function(r) {
      if (r.length > width) width = r.length;
    });
    if (width === 0) {
      fail("INOUT_E002", "There are no columns: every row in the input is empty");
    }
    var names, data;
    if (hasHeader) {
      names = grid[0].slice();
      data = grid.slice(1);
    } else {
      names = [];
      for (var i = 0; i < width; i++) names.push("Column " + (i + 1));
      data = grid.slice();
    }
    while (names.length < width) names.push("Column " + (names.length + 1));
    var dd = dedupeNames(names);
    var rows = data.map(function(r) {
      var out = [];
      for (var j = 0; j < width; j++) out.push(r[j] === void 0 ? "" : String(r[j]));
      return out;
    });
    return { columns: dd.names, rows, notes: dd.notes };
  }
  function objectsToTable(objs) {
    var cols = [], seen = {};
    objs.forEach(function(o) {
      if (o && typeof o === "object") {
        Object.keys(o).forEach(function(k) {
          if (!seen[k]) {
            seen[k] = true;
            cols.push(k);
          }
        });
      }
    });
    if (!cols.length) {
      fail("INOUT_E002", "Objects have no keys: no column names could be taken from the objects");
    }
    var rows = objs.map(function(o) {
      return cols.map(function(k) {
        return o ? fmtVal(o[k]) : "";
      });
    });
    return { columns: cols, rows, notes: [] };
  }
  function jsonToTable(text) {
    if (typeof text !== "string") {
      fail("INOUT_E015", "JSON input must be text (a string), got " + (text === null ? "null" : typeof text));
    }
    var data;
    try {
      data = JSON.parse(text);
    } catch (e) {
      fail("INOUT_E004", "Could not parse as JSON: " + (e && e.message || e));
    }
    if (Array.isArray(data)) {
      if (!data.length) {
        fail("INOUT_E001", "Empty array: the JSON input is an array with no elements");
      }
      var first = data[0];
      if (first && typeof first === "object" && !Array.isArray(first)) return objectsToTable(data);
      if (Array.isArray(first)) {
        var grid = data.map(function(r) {
          return r.map(fmtVal);
        });
        return gridToTable(grid, true);
      }
      return { columns: ["Value"], rows: data.map(function(v) {
        return [fmtVal(v)];
      }), notes: [] };
    }
    if (data && typeof data === "object") return objectsToTable([data]);
    fail("INOUT_E005", "Top-level JSON value must be an array or an object, got " + (data === null ? "null" : typeof data) + " (" + String(data) + ")");
  }
  function inferTypes(columns, rows) {
    return columns.map(function(name, j) {
      var ints = 0, doubles = 0, strings = 0, codes = 0, empties = 0, needsBig = false;
      for (var i = 0; i < rows.length; i++) {
        var raw = rows[i][j];
        if (raw === "" || raw === null || raw === void 0) {
          empties++;
          continue;
        }
        var t = String(raw).trim();
        if (t === "") {
          empties++;
          continue;
        }
        if (INT_RE.test(t)) {
          if (/^-?0\d/.test(t)) {
            codes++;
            continue;
          }
          ints++;
          var b = BigInt(t);
          if (b > /* @__PURE__ */ BigInt("2147483647") || b < -/* @__PURE__ */ BigInt("2147483648")) needsBig = true;
        } else if (NUM_RE.test(t)) {
          doubles++;
        } else {
          strings++;
        }
      }
      var type;
      if (strings > 0 && ints + doubles > 0) type = "MIXED";
      else if (strings > 0) type = "UTF8";
      else if (codes > 0) type = "UTF8";
      else if (doubles > 0) type = "DOUBLE";
      else if (ints > 0) type = needsBig ? "INT64" : "INT32";
      else type = "UTF8";
      return { name, type, ints, doubles, strings, codes, empties };
    });
  }
  function convertValue(raw, type) {
    if (raw === "" || raw === null || raw === void 0) return null;
    var t = String(raw).trim();
    if (t === "" && type !== "UTF8") return null;
    if (type === "INT32" || type === "DOUBLE") return Number(t);
    if (type === "INT64") {
      try {
        return BigInt(t);
      } catch (e) {
        fail("INOUT_E014", 'Value "' + t + '" cannot be converted to INT64: ' + (e && e.message || e));
      }
    }
    return raw;
  }
  function mixedColumns(types) {
    var out = [];
    types.forEach(function(t) {
      if (t.type === "MIXED") out.push(t.name);
    });
    return out;
  }
  var TYPE_OVERRIDES = { string: "UTF8", int32: "INT32", int64: "INT64", double: "DOUBLE" };
  function applyTypeOverrides(types, columns, rows, overrides) {
    Object.keys(overrides).forEach(function(name) {
      var j = columns.indexOf(name);
      if (j === -1) {
        fail("INOUT_E016", 'columnTypes names a column that is not in the table: "' + name + '"');
      }
      var target = TYPE_OVERRIDES[String(overrides[name]).toLowerCase()];
      if (!target) {
        fail("INOUT_E016", 'columnTypes for column "' + name + '" has an unsupported type "' + overrides[name] + '"; use one of: string, int32, int64, double');
      }
      if (target !== "UTF8") {
        for (var i = 0; i < rows.length; i++) {
          var raw = rows[i][j];
          if (raw === "" || raw === null || raw === void 0) continue;
          var t = String(raw).trim();
          if (t === "") continue;
          var ok = target === "DOUBLE" ? NUM_RE.test(t) : INT_RE.test(t);
          if (!ok) {
            fail("INOUT_E014", 'Value "' + t + '" in column "' + name + '" (row ' + (i + 1) + ") cannot be converted to the overridden type " + target);
          }
        }
      }
      types[j].type = target;
      types[j].overridden = true;
    });
    return types;
  }
  function buildParquetBuffer(H, columns, rows, options) {
    if (!Array.isArray(columns) || !Array.isArray(rows)) {
      fail("INOUT_E013", "buildParquetBuffer needs a columns array and a rows array, got columns=" + (Array.isArray(columns) ? "array" : typeof columns) + ", rows=" + (Array.isArray(rows) ? "array" : typeof rows));
    }
    if (!columns.length) {
      fail("INOUT_E002", "There are no columns: the table's columns array is empty");
    }
    validateColumnNames(columns);
    if (!rows.length) {
      fail("INOUT_E003", "There are no rows to write: the table has " + columns.length + " column(s) but 0 data rows");
    }
    var types = inferTypes(columns, rows);
    if (options && options.columnTypes) {
      types = applyTypeOverrides(types, columns, rows, options.columnTypes);
    }
    var mixed = mixedColumns(types);
    if (mixed.length) {
      fail("INOUT_E006", "Cannot write to Parquet because some columns have mixed types: " + mixed.join(", ") + " (numbers and strings share a column; split the column or make its values uniform)");
    }
    var WRITER_TYPE = { UTF8: "STRING", INT32: "INT32", INT64: "INT64", DOUBLE: "DOUBLE" };
    var columnData = columns.map(function(name, j) {
      return {
        name,
        type: WRITER_TYPE[types[j].type],
        nullable: types[j].empties > 0,
        data: rows.map(function(r) {
          return convertValue(r[j], types[j].type);
        })
      };
    });
    var buffer;
    try {
      buffer = H.parquetWriteBuffer({ columnData });
    } catch (e) {
      fail("INOUT_E012", "The Parquet writer failed: " + (e && e.message || e));
    }
    return { buffer, types };
  }
  function toArrayBuffer(b) {
    if (b instanceof ArrayBuffer) return b;
    if (ArrayBuffer.isView(b)) return b.buffer.slice(b.byteOffset, b.byteOffset + b.byteLength);
    return b;
  }
  function parquetToTable(H, buffer, maxRows) {
    var read;
    try {
      if (buffer === null || buffer === void 0) {
        fail("INOUT_E009", "No data was provided to read as Parquet (input is " + buffer + ")");
      }
      buffer = toArrayBuffer(buffer);
      var meta;
      try {
        meta = H.parquetMetadata(buffer);
      } catch (e) {
        fail("INOUT_E009", "Could not read Parquet metadata: " + (e && e.message || e));
      }
      var total = Number(meta.num_rows);
      var readRows = Math.min(total, maxRows);
      var leafNames = meta.schema.filter(function(s) {
        return s.num_children === void 0 || s.num_children === 0;
      }).slice(1).map(function(s) {
        return s.name;
      });
      read = H.parquetReadObjects({
        file: buffer,
        compressors: H.compressors,
        rowStart: 0,
        rowEnd: readRows
      });
    } catch (e) {
      if (e && e.name === "InoutError") return Promise.reject(e);
      return Promise.reject(ERRORS ? ERRORS.create(
        "INOUT_E009",
        "Could not read Parquet rows: " + (e && e.message || e)
      ) : e);
    }
    return read.then(function(objs) {
      var t;
      if (objs.length) {
        t = objectsToTable(objs);
      } else {
        t = { columns: leafNames, rows: [], notes: [] };
      }
      return { columns: t.columns, rows: t.rows, notes: t.notes, total, truncated: total > maxRows };
    }).catch(function(e) {
      if (e && e.name === "InoutError") throw e;
      fail("INOUT_E009", "Could not read Parquet rows: " + (e && e.message || e));
    });
  }
  function toCsvText(columns, rows) {
    function cell(v) {
      var s = v === null || v === void 0 ? "" : String(v);
      if (/[",\r\n]/.test(s)) return '"' + s.replace(/"/g, '""') + '"';
      return s;
    }
    var lines = [columns.map(cell).join(",")];
    rows.forEach(function(r) {
      lines.push(r.map(cell).join(","));
    });
    return "\uFEFF" + lines.join("\r\n");
  }
  function toJsonText(columns, rows) {
    if (!Array.isArray(columns) || !Array.isArray(rows)) {
      fail("INOUT_E013", "toJsonText needs a columns array and a rows array, got columns=" + (Array.isArray(columns) ? "array" : typeof columns) + ", rows=" + (Array.isArray(rows) ? "array" : typeof rows));
    }
    validateColumnNames(columns);
    var types = inferTypes(columns, rows);
    var objs = rows.map(function(r) {
      var o = {};
      columns.forEach(function(name, j) {
        var ty = types[j].type;
        if (ty === "MIXED" || ty === "UTF8") {
          o[name] = r[j] === "" ? null : r[j];
        } else if (ty === "INT64") {
          var v = convertValue(r[j], ty);
          o[name] = v === null ? null : v <= SAFE_MAX && v >= -SAFE_MAX ? Number(v) : v.toString();
        } else {
          o[name] = convertValue(r[j], ty);
        }
      });
      return o;
    });
    return JSON.stringify(objs, null, 2);
  }
  return {
    fmtVal,
    parseCsv,
    parseTsv,
    gridToTable,
    objectsToTable,
    jsonToTable,
    inferTypes,
    convertValue,
    mixedColumns,
    validateColumnNames,
    buildParquetBuffer,
    parquetToTable,
    toCsvText,
    toJsonText,
    errors: ERRORS
  };
})();
if (typeof module !== "undefined" && module.exports) {
  module.exports = INOUT_CORE;
}
if (typeof window !== "undefined") {
  window.INOUT_CORE = INOUT_CORE;
}
(function() {
  "use strict";
  var core = null;
  var H = null;
  var ERRORS = null;
  var XLSX = null;
  if (typeof module !== "undefined" && module.exports) {
    try {
      ERRORS = require("./errors.js");
    } catch (e) {
      ERRORS = null;
    }
  }
  if (!ERRORS && typeof window !== "undefined") {
    ERRORS = window.INOUT_ERRORS || null;
  }
  function fail(code, detail) {
    if (ERRORS) throw ERRORS.create(code, detail);
    var err = new Error("[" + code + "] " + detail);
    err.name = "InoutError";
    err.code = code;
    throw err;
  }
  function checkTable(table, fnName) {
    if (!table || !Array.isArray(table.columns) || !Array.isArray(table.rows)) {
      fail("INOUT_E013", fnName + " needs a table { columns: string[], rows: string[][] }, got " + (table === null ? "null" : typeof table) + (table && !Array.isArray(table.columns) ? " with columns=" + typeof table.columns : "") + (table && !Array.isArray(table.rows) ? " with rows=" + typeof table.rows : ""));
    }
  }
  if (typeof module !== "undefined" && module.exports) {
    var fs = require("fs");
    var path = require("path");
    var vm = require("vm");
    globalThis.window = globalThis;
    var bundleCode = fs.readFileSync(path.join(__dirname, "vendor", "hyparquet-bundle.js"), "utf8");
    vm.runInThisContext(bundleCode, { filename: "hyparquet-bundle.js" });
    H = globalThis.HYPARQUET;
    core = require("./inout-core.js");
    XLSX = require("./xlsx.js");
  } else if (typeof window !== "undefined") {
    H = window.HYPARQUET;
    core = window.INOUT_CORE;
    XLSX = window.INOUT_XLSX || null;
  }
  if (!H) {
    fail("INOUT_E010", "hyparquet bundle is not loaded (window.HYPARQUET is missing)");
  }
  if (!core) {
    fail("INOUT_E011", "inout-core.js is not loaded (window.INOUT_CORE is missing)");
  }
  var DEFAULT_MAX_ROWS = 3e5;
  function toU8(bytes, what) {
    if (bytes instanceof Uint8Array) return bytes;
    if (bytes instanceof ArrayBuffer) return new Uint8Array(bytes);
    if (bytes && bytes.buffer instanceof ArrayBuffer && typeof bytes.byteLength === "number") {
      return new Uint8Array(bytes.buffer, bytes.byteOffset || 0, bytes.byteLength);
    }
    fail("INOUT_E017", what + " needs bytes (ArrayBuffer, Uint8Array or Buffer), got " + (bytes === null ? "null" : typeof bytes));
  }
  var ENCODING_ALIASES = {
    "utf8": "utf-8",
    "utf-8": "utf-8",
    "shift_jis": "shift_jis",
    "shift-jis": "shift_jis",
    "shiftjis": "shift_jis",
    "sjis": "shift_jis",
    "cp932": "shift_jis",
    "ms932": "shift_jis",
    "windows-31j": "shift_jis",
    "x-sjis": "shift_jis",
    "eucjp": "euc-jp",
    "euc-jp": "euc-jp",
    "euc_jp": "euc-jp",
    "utf-16le": "utf-16le",
    "utf-16be": "utf-16be"
  };
  function makeDecoder(label, fatal) {
    try {
      return new TextDecoder(label, { fatal: !!fatal });
    } catch (e) {
      fail("INOUT_E017", 'This environment cannot decode "' + label + '" (' + (e && e.message || e) + ")");
    }
  }
  function decodeText(bytes, encoding) {
    var u8 = toU8(bytes, "decodeText");
    var want = String(encoding || "auto").toLowerCase();
    var notes = [], label, auto = false;
    if (want === "auto") {
      auto = true;
      if (u8[0] === 239 && u8[1] === 187 && u8[2] === 191) label = "utf-8";
      else if (u8[0] === 255 && u8[1] === 254) label = "utf-16le";
      else if (u8[0] === 254 && u8[1] === 255) label = "utf-16be";
      else {
        try {
          return { text: makeDecoder("utf-8", true).decode(u8), encoding: "utf-8", notes };
        } catch (e) {
          if (e && e.code === "INOUT_E017") throw e;
          label = "shift_jis";
        }
      }
    } else {
      label = ENCODING_ALIASES[want];
      if (!label) {
        fail("INOUT_E017", 'Unknown encoding "' + encoding + '". Use auto, utf-8, shift_jis, euc-jp, utf-16le or utf-16be');
      }
    }
    var text = makeDecoder(label, false).decode(u8);
    if (auto && label === "shift_jis") {
      notes.push("The file is not valid UTF-8, so it was decoded as Shift_JIS (Windows-31J)");
    }
    var bad = (text.match(/\uFFFD/g) || []).length;
    if (bad > 0) {
      notes.push("Warning: " + bad + " character(s) could not be decoded as " + label + (auto ? "; if the text looks wrong, pass the encoding explicitly" : "; check that this is the right encoding"));
    }
    return { text, encoding: label, notes };
  }
  function tableFromBytes(parse, bytes, options) {
    options = options || {};
    var d = decodeText(bytes, options.encoding);
    var table = parse(d.text, options.hasHeader);
    table.encoding = d.encoding;
    table.notes = d.notes.concat(table.notes || []);
    return table;
  }
  function needXlsx() {
    if (!XLSX) {
      fail("INOUT_E011", 'xlsx.js is not loaded (window.INOUT_XLSX is missing). Add <script src="lib/xlsx.js"> before lib/index.js to read .xlsx files');
    }
  }
  function xlsxSheetToTable(sheet, hasHeader) {
    var table = core.gridToTable(sheet.grid, hasHeader !== false);
    table.sheetName = sheet.sheetName;
    table.notes = sheet.notes.concat(table.notes || []);
    return table;
  }
  var INOUT2 = null;
  var api = {
    /** The underlying conversion core (all functions of inout-core.js). */
    core,
    /** The underlying Parquet engine (hyparquet + hyparquet-writer). */
    hyparquet: H,
    /** The error dictionary module: { definitions, lookup, InoutError }. */
    errors: ERRORS,
    /** The structured error class (errors carry .code and .remedy). */
    InoutError: ERRORS ? ERRORS.InoutError : null,
    /**
     * Raw bytes of a CSV file -> table, decoding the text first.
     * options: { encoding: 'auto' | 'utf-8' | 'shift_jis' | ..., hasHeader: true }
     * The table also carries .encoding (what was used) and notes about it.
     */
    tableFromCsvBytes: function(bytes, options) {
      return tableFromBytes(function(t, h) {
        return INOUT2.tableFromCsv(t, h);
      }, bytes, options);
    },
    /** Raw bytes of a TSV file -> table (same options as tableFromCsvBytes). */
    tableFromTsvBytes: function(bytes, options) {
      return tableFromBytes(function(t, h) {
        return INOUT2.tableFromTsv(t, h);
      }, bytes, options);
    },
    /** Raw bytes of a text file -> { text, encoding, notes }. */
    decodeText,
    /**
     * .xlsx bytes -> Promise<table> for one sheet.
     * options: { sheet: name | 1-based number (default: first sheet), hasHeader: true }
     * The table also carries .sheetName. Dates become ISO text; see lib/xlsx.js.
     */
    tableFromXlsx: function(bytes, options) {
      options = options || {};
      return Promise.resolve().then(function() {
        needXlsx();
        return XLSX.open(bytes);
      }).then(function(wb) {
        return wb.readSheet(options.sheet);
      }).then(function(sheet) {
        return xlsxSheetToTable(sheet, options.hasHeader);
      });
    },
    /**
     * .xlsx bytes -> Promise<{ sheetNames, readSheet(sheet?, { hasHeader }) }>.
     * Opens the workbook once so several sheets can be read cheaply.
     */
    openXlsx: function(bytes) {
      return Promise.resolve().then(function() {
        needXlsx();
        return XLSX.open(bytes);
      }).then(function(wb) {
        return {
          sheetNames: wb.sheetNames,
          readSheet: function(sheet, options) {
            return wb.readSheet(sheet).then(function(r) {
              return xlsxSheetToTable(r, options && options.hasHeader);
            });
          }
        };
      });
    },
    /** CSV text -> table. hasHeader: whether the first row is a header. */
    tableFromCsv: function(text, hasHeader) {
      return core.gridToTable(core.parseCsv(text), hasHeader !== false);
    },
    /** TSV text (e.g. pasted from a spreadsheet) -> table. */
    tableFromTsv: function(text, hasHeader) {
      return core.gridToTable(core.parseTsv(text), hasHeader !== false);
    },
    /** JSON text (array of objects / array of arrays / single object) -> table. */
    tableFromJson: function(text) {
      return core.jsonToTable(text);
    },
    /**
     * Parquet bytes (ArrayBuffer or Uint8Array) -> Promise<table>.
     * The result also carries { total, truncated } from the reader.
     * Reading is capped at maxRows (default 300000) to stay usable
     * in a browser tab; `truncated` tells you the cap was hit.
     */
    readParquet: function(bytes, maxRows) {
      return core.parquetToTable(H, bytes, maxRows || DEFAULT_MAX_ROWS);
    },
    /**
     * table -> { buffer, types } where buffer is a Parquet ArrayBuffer and
     * types is the inferred per-column type list. Throws an InoutError
     * (with code and reason) if a column mixes numbers and strings, if a
     * column name is duplicated or empty, or if there are no rows.
     *
     * options.columnTypes pins a column to a type instead of the inferred
     * one: writeParquet(table, { columnTypes: { municipality_code:
     * 'string' } }). Values: 'string' | 'int32' | 'int64' | 'double'.
     * Use it for code columns, so every file of a series gets the same
     * schema even when one file has no zero-padded values.
     */
    writeParquet: function(table, options) {
      checkTable(table, "writeParquet");
      return core.buildParquetBuffer(H, table.columns, table.rows, options);
    },
    /** table -> CSV text (UTF-8 BOM, CRLF), ready to open in a spreadsheet. */
    toCsv: function(table) {
      checkTable(table, "toCsv");
      return core.toCsvText(table.columns, table.rows);
    },
    /** table -> JSON text (values converted to the inferred types). */
    toJson: function(table) {
      checkTable(table, "toJson");
      return core.toJsonText(table.columns, table.rows);
    },
    /** table -> inferred per-column types: [{name, type, ...counts}] */
    inferTypes: function(table) {
      checkTable(table, "inferTypes");
      return core.inferTypes(table.columns, table.rows);
    }
  };
  INOUT2 = api;
  if (typeof module !== "undefined" && module.exports) {
    module.exports = api;
  }
  if (typeof window !== "undefined") {
    window.INOUT = api;
  }
})();
