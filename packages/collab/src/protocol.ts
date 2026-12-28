/**
 * @rspreadsheet/collab — RSWS v1 Binary WebSocket Frame Codec (Little-Endian)
 *
 * Implements the 6 `RSWS v1` binary frames
 * with explicit `flags: u8` headers (zero ambiguous trailing optional fields):
 * - 0x01 CLIENT_HELLO:
 *     [tag: u8][ver: u8][flags: u8][roomId: u16str][auth: u16str][sv: u32bytes]
 *     [displayName?: u16str if flags & 0x01]
 * - 0x02 SERVER_WELCOME:
 *     [tag: u8][peerId: u32][colorSlot: u8][missingDelta: u32bytes]
 *     [peerCount: u16][PresenceRecord * peerCount]
 * - 0x03 OP_DELTA:
 *     [tag: u8][flags: u8][delta: u32bytes]
 *     [originPeerId?: u32 if flags & 0x01][clientSeq?: u64 if flags & 0x02]
 * - 0x04 PRESENCE_UPDATE:
 *     [tag: u8][PresenceRecord]
 *     where PresenceRecord = [flags: u8][peerId: u32][colorSlot: u8][sheetId: u16][name: u16str]
 *       flags bit0 (0x01): hasCursor
 *       flags bit1 (0x02): hasSelection
 *       flags bit2 (0x04): isLeaving
 *       flags bit3 (0x08): coordIsStableU64 (0 = u32 visual row/col, 1 = u64 StableId RowId/ColId)
 * - 0x05 ACK_CHECKPOINT:
 *     [tag: u8][flags: u8][stateVector: u32bytes]
 *     [serverTimestampMs?: u64 if flags & 0x01][ackedClientSeq?: u64 if flags & 0x02]
 * - 0x7F ERROR_FRAME:
 *     [tag: u8][errorCode: u16][reason: u16str]
 *
 * Hard invariant: Any frame exceeding `MAX_RSWS_FRAME_BYTES` (16 MiB) is
 * rejected as a whole with `RswsProtocolError('FRAME_TOO_LARGE')` — never
 * silently truncated.
 *
 * Licensed under MIT OR Apache-2.0.
 */

import type {
  CellCoord,
  CellRange,
  StableCellCoord,
  StableCellRange,
  SyncPeerPresence,
} from './types.js';

export const RSWS_PROTOCOL_VERSION = 2;

/** Hard upper limit per WebSocket binary frame: 16 MiB (16,777,216 bytes). */
export const MAX_RSWS_FRAME_BYTES = 16 * 1024 * 1024;

/** Maximum valid peer color slot index (0..11 inclusive, 12 slots total). */
export const MAX_COLOR_SLOT = 11;

/** Minimum allowed collaboration room timezone offset in minutes (`-12:00` = `-720`). */
export const MIN_ROOM_TIMEZONE_OFFSET_MINUTES = -720;

/** Maximum allowed collaboration room timezone offset in minutes (`+14:00` = `+840`). */
export const MAX_ROOM_TIMEZONE_OFFSET_MINUTES = 840;

/** Prefix-free extended SERVER_WELCOME wire tag (`0x08`) carrying upfront `flags: u8`. */
const SERVER_WELCOME_EXT_TAG = 0x08;

export const ServerWelcomeExtFlags = {
  HasTimezoneOffset: 0x01,
} as const;

const SERVER_WELCOME_EXT_FLAGS_MASK = ServerWelcomeExtFlags.HasTimezoneOffset;

const MAX_U8 = 0xff;
const MAX_U16 = 0xffff;
const MAX_U32 = 0xffffffff;
const MAX_U64 = 0xffffffffffffffffn;
const MAX_SAFE_BIGINT = BigInt(Number.MAX_SAFE_INTEGER);

export const ClientHelloFlags = {
  HasDisplayName: 0x01,
} as const;

const CLIENT_HELLO_FLAGS_MASK = ClientHelloFlags.HasDisplayName;

export const OpDeltaFlags = {
  HasOriginPeerId: 0x01,
  HasClientSeq: 0x02,
} as const;

const OP_DELTA_FLAGS_MASK = OpDeltaFlags.HasOriginPeerId | OpDeltaFlags.HasClientSeq;

export const PresenceFlags = {
  HasCursor: 0x01,
  HasSelection: 0x02,
  IsLeaving: 0x04,
  CoordIsStableU64: 0x08,
} as const;

const PRESENCE_FLAGS_MASK =
  PresenceFlags.HasCursor |
  PresenceFlags.HasSelection |
  PresenceFlags.IsLeaving |
  PresenceFlags.CoordIsStableU64;

export const AckCheckpointFlags = {
  HasServerTimestamp: 0x01,
  HasAckedClientSeq: 0x02,
} as const;

const ACK_CHECKPOINT_FLAGS_MASK =
  AckCheckpointFlags.HasServerTimestamp | AckCheckpointFlags.HasAckedClientSeq;

/** Prefix-free attributed ERROR_FRAME wire tag (`0x7D`) carrying upfront `flags: u8`. */
const ERROR_FRAME_ATTRIBUTED_TAG = 0x7d;

export const ErrorFrameExtFlags = {
  HasRejectedClientSeq: 0x01,
} as const;

const ERROR_FRAME_EXT_FLAGS_MASK = ErrorFrameExtFlags.HasRejectedClientSeq;

export const RswsFrameType = {
  ClientHello: 0x01,
  ServerWelcome: 0x02,
  OpDelta: 0x03,
  PresenceUpdate: 0x04,
  AckCheckpoint: 0x05,
  ErrorFrame: 0x7f,
} as const;

export type RswsFrameTypeValue = (typeof RswsFrameType)[keyof typeof RswsFrameType];

export const RswsErrorCode = {
  InvalidProtocol: 1001,
  MalformedFrame: 1002,
  FrameTooLarge: 1003,
  AuthFailed: 2001,
  AuthExpired: 2002,
  RoomNotFound: 2003,
  ForbiddenWrite: 2004,
  RateLimited: 3001,
  ServerBusy: 3002,
  SaveFailed: 4001,
  AttachmentsOmitted: 4002,
  InternalError: 5000,
} as const;

export type RswsErrorCodeValue = (typeof RswsErrorCode)[keyof typeof RswsErrorCode];

export type RswsProtocolErrorCode =
  | 'FRAME_TOO_LARGE'
  | 'EMPTY_FRAME'
  | 'UNKNOWN_FRAME_TYPE'
  | 'UNSUPPORTED_PROTOCOL_VERSION'
  | 'TRUNCATED_FRAME'
  | 'TRAILING_BYTES'
  | 'INVALID_UTF8'
  | 'INVALID_FIELD';

export class RswsProtocolError extends Error {
  readonly code: RswsProtocolErrorCode;
  readonly byteLength?: number;
  readonly maxBytes?: number;

  constructor(
    code: RswsProtocolErrorCode,
    message: string,
    details?: { readonly byteLength?: number; readonly maxBytes?: number },
  ) {
    super(message);
    this.name = 'RswsProtocolError';
    this.code = code;
    if (details?.byteLength !== undefined) {
      this.byteLength = details.byteLength;
    }
    if (details?.maxBytes !== undefined) {
      this.maxBytes = details.maxBytes;
    }
  }
}

export interface ClientHelloFrame {
  readonly type: typeof RswsFrameType.ClientHello;
  readonly protocolVersion: number;
  readonly roomId: string;
  readonly authTokenOrPin: string;
  readonly stateVector: Uint8Array;
  readonly displayName?: string;
}

export interface ServerWelcomeFrame {
  readonly type: typeof RswsFrameType.ServerWelcome;
  readonly assignedPeerId: number;
  readonly colorSlot: number;
  readonly missingDelta: Uint8Array;
  readonly activePeers: readonly SyncPeerPresence[];
  /** Canonical room timezone offset in minutes relative to UTC (`-720..840`, default `0`). */
  readonly roomTimezoneOffsetMinutes?: number;
}

export interface OpDeltaFrame {
  readonly type: typeof RswsFrameType.OpDelta;
  readonly delta: Uint8Array;
  readonly originPeerId?: number;
  /** Monotonic client op sequence echoed back in `ACK_CHECKPOINT.ackedClientSeq`. */
  readonly clientSeq?: number;
}

export interface PresenceUpdateFrame {
  readonly type: typeof RswsFrameType.PresenceUpdate;
  readonly presence: SyncPeerPresence;
  readonly leaving?: boolean;
}

export interface AckCheckpointFrame {
  readonly type: typeof RswsFrameType.AckCheckpoint;
  readonly stateVector: Uint8Array;
  readonly serverTimestampMs?: number;
  /** Exact `clientSeq` from `OP_DELTA` durably persisted in server WAL. */
  readonly ackedClientSeq?: number;
}

export interface ErrorFrame {
  readonly type: typeof RswsFrameType.ErrorFrame;
  readonly errorCode: number;
  readonly reason: string;
  /** Optional `OP_DELTA.clientSeq` identifying the exact rejected edit. */
  readonly rejectedClientSeq?: number;
}

export type RswsFrame =
  | ClientHelloFrame
  | ServerWelcomeFrame
  | OpDeltaFrame
  | PresenceUpdateFrame
  | AckCheckpointFrame
  | ErrorFrame;

export interface RswsCodecOptions {
  /** Override maximum allowed frame size (must be > 0 and <= `MAX_RSWS_FRAME_BYTES`). */
  readonly maxFrameBytes?: number;
}

const textEncoder = new TextEncoder();
const textDecoder = new TextDecoder('utf-8', { fatal: true });

/** Returns true when a server `ERROR_FRAME` code represents a transient/retryable error. */
export function isRetryableRswsErrorCode(errorCode: number): boolean {
  return (
    errorCode === RswsErrorCode.RateLimited ||
    errorCode === RswsErrorCode.ServerBusy ||
    errorCode === RswsErrorCode.InternalError ||
    (errorCode >= 3000 && errorCode < 4000) ||
    (errorCode >= 5000 && errorCode < 6000)
  );
}

/**
 * Encodes an `RswsFrame` into a little-endian binary `Uint8Array`.
 * Rejects the entire frame with `RswsProtocolError('FRAME_TOO_LARGE')` if it
 * would exceed `maxFrameBytes` (default 16 MiB). Never truncates.
 */
export function encodeRswsFrame(frame: RswsFrame, options?: RswsCodecOptions): Uint8Array {
  const maxBytes = resolveMaxBytes(options?.maxFrameBytes);

  switch (frame.type) {
    case RswsFrameType.ClientHello:
      return encodeClientHello(frame, maxBytes);
    case RswsFrameType.ServerWelcome:
      return encodeServerWelcome(frame, maxBytes);
    case RswsFrameType.OpDelta:
      return encodeOpDelta(frame, maxBytes);
    case RswsFrameType.PresenceUpdate:
      return encodePresenceUpdate(frame, maxBytes);
    case RswsFrameType.AckCheckpoint:
      return encodeAckCheckpoint(frame, maxBytes);
    case RswsFrameType.ErrorFrame:
      return encodeErrorFrame(frame, maxBytes);
    default: {
      const exhaustive: never = frame;
      throw new RswsProtocolError(
        'UNKNOWN_FRAME_TYPE',
        `Unsupported RSWS frame type: ${String((exhaustive as { type?: unknown }).type)}`,
      );
    }
  }
}

/**
 * Decodes a little-endian binary `Uint8Array` (or `ArrayBuffer`) into an `RswsFrame`.
 * Strictly enforces length boundaries, UTF-8 validity, field ranges, no trailing
 * bytes, and the 16 MiB hard frame ceiling.
 */
export function decodeRswsFrame(
  input: Uint8Array | ArrayBuffer,
  options?: RswsCodecOptions,
): RswsFrame {
  const maxBytes = resolveMaxBytes(options?.maxFrameBytes);
  let bytes: Uint8Array;
  if (input instanceof Uint8Array) {
    bytes = input;
  } else if (input instanceof ArrayBuffer) {
    bytes = new Uint8Array(input);
  } else {
    throw new RswsProtocolError(
      'INVALID_FIELD',
      'decodeRswsFrame input must be a Uint8Array or ArrayBuffer.',
    );
  }

  if (bytes.byteLength === 0) {
    throw new RswsProtocolError('EMPTY_FRAME', 'RSWS frame cannot be empty (0 bytes).', {
      byteLength: 0,
      maxBytes,
    });
  }
  if (bytes.byteLength > maxBytes) {
    throw new RswsProtocolError(
      'FRAME_TOO_LARGE',
      `RSWS frame size ${bytes.byteLength} bytes exceeds limit of ${maxBytes} bytes (16 MiB); frame rejected without truncation.`,
      { byteLength: bytes.byteLength, maxBytes },
    );
  }

  const reader = new BinaryReader(bytes);
  const tag = reader.readU8();

  let frame: RswsFrame;
  switch (tag) {
    case RswsFrameType.ClientHello:
      frame = decodeClientHello(reader);
      break;
    case RswsFrameType.ServerWelcome:
      frame = decodeServerWelcome(reader);
      break;
    case SERVER_WELCOME_EXT_TAG:
      frame = decodeServerWelcomeExt(reader);
      break;
    case RswsFrameType.OpDelta:
      frame = decodeOpDelta(reader);
      break;
    case RswsFrameType.PresenceUpdate:
      frame = decodePresenceUpdate(reader);
      break;
    case RswsFrameType.AckCheckpoint:
      frame = decodeAckCheckpoint(reader);
      break;
    case RswsFrameType.ErrorFrame:
      frame = decodeErrorFrame(reader);
      break;
    case ERROR_FRAME_ATTRIBUTED_TAG:
      frame = decodeAttributedErrorFrame(reader);
      break;
    default:
      throw new RswsProtocolError(
        'UNKNOWN_FRAME_TYPE',
        `Unknown RSWS frame tag 0x${tag.toString(16).padStart(2, '0')}.`,
      );
  }

  if (reader.remaining !== 0) {
    throw new RswsProtocolError(
      'TRAILING_BYTES',
      `Unexpected ${reader.remaining} trailing byte(s) after RSWS frame 0x${tag.toString(16).padStart(2, '0')}.`,
      { byteLength: bytes.byteLength },
    );
  }

  return frame;
}

/* ============================================================================
 * Encoders
 * ============================================================================ */

function encodeClientHello(frame: ClientHelloFrame, maxBytes: number): Uint8Array {
  assertUintRange(frame.protocolVersion, 1, MAX_U8, 'protocolVersion');
  if (frame.protocolVersion !== RSWS_PROTOCOL_VERSION) {
    const guidance =
      frame.protocolVersion < RSWS_PROTOCOL_VERSION
        ? 'client update required'
        : 'server update required';
    throw new RswsProtocolError(
      'UNSUPPORTED_PROTOCOL_VERSION',
      `Unsupported RSWS protocol version ${frame.protocolVersion}; expected ${RSWS_PROTOCOL_VERSION} (${guidance}).`,
    );
  }
  const roomBytes = encodeU16StringBytes(frame.roomId, 'roomId');
  const authBytes = encodeU16StringBytes(frame.authTokenOrPin, 'authTokenOrPin');
  assertUint8Array(frame.stateVector, 'stateVector');
  const displayBytes =
    frame.displayName !== undefined
      ? encodeU16StringBytes(frame.displayName, 'displayName')
      : undefined;
  const flags = displayBytes !== undefined ? ClientHelloFlags.HasDisplayName : 0;

  const totalBytes =
    1 + // tag
    1 + // protocolVersion
    1 + // flags
    2 + roomBytes.byteLength +
    2 + authBytes.byteLength +
    4 + frame.stateVector.byteLength +
    (displayBytes !== undefined ? 2 + displayBytes.byteLength : 0);

  assertFrameLimit(totalBytes, maxBytes);

  const writer = new BinaryWriter(totalBytes);
  writer.writeU8(RswsFrameType.ClientHello);
  writer.writeU8(frame.protocolVersion);
  writer.writeU8(flags);
  writer.writeU16Bytes(roomBytes);
  writer.writeU16Bytes(authBytes);
  writer.writeU32Bytes(frame.stateVector);
  if (displayBytes !== undefined) {
    writer.writeU16Bytes(displayBytes);
  }
  return writer.bytes;
}

function encodeServerWelcome(frame: ServerWelcomeFrame, maxBytes: number): Uint8Array {
  assertUintRange(frame.assignedPeerId, 0, MAX_U32, 'assignedPeerId');
  assertUintRange(frame.colorSlot, 0, MAX_COLOR_SLOT, 'colorSlot');
  assertUint8Array(frame.missingDelta, 'missingDelta');
  if (!Array.isArray(frame.activePeers)) {
    throw new RswsProtocolError('INVALID_FIELD', 'activePeers must be an array.');
  }
  assertUintRange(frame.activePeers.length, 0, MAX_U16, 'activePeers.length');

  const tzOffset = frame.roomTimezoneOffsetMinutes ?? 0;
  if (
    typeof tzOffset !== 'number' ||
    !Number.isInteger(tzOffset) ||
    tzOffset < MIN_ROOM_TIMEZONE_OFFSET_MINUTES ||
    tzOffset > MAX_ROOM_TIMEZONE_OFFSET_MINUTES
  ) {
    throw new RswsProtocolError(
      'INVALID_FIELD',
      `Field "roomTimezoneOffsetMinutes" must be an integer in ${MIN_ROOM_TIMEZONE_OFFSET_MINUTES}..${MAX_ROOM_TIMEZONE_OFFSET_MINUTES}, got ${String(tzOffset)}.`,
    );
  }

  const encodedPeers = frame.activePeers.map((peer) => preparePresenceRecord(peer, false));
  let peersByteLength = 0;
  for (const p of encodedPeers) {
    peersByteLength += p.byteLength;
  }

  const hasNonUtcTz = tzOffset !== 0;
  const totalBytes =
    1 + // tag
    (hasNonUtcTz ? 1 : 0) + // ext flags
    4 + // assignedPeerId
    1 + // colorSlot
    4 + frame.missingDelta.byteLength +
    2 + peersByteLength +
    (hasNonUtcTz ? 2 : 0);

  assertFrameLimit(totalBytes, maxBytes);

  const writer = new BinaryWriter(totalBytes);
  if (hasNonUtcTz) {
    writer.writeU8(SERVER_WELCOME_EXT_TAG);
    writer.writeU8(ServerWelcomeExtFlags.HasTimezoneOffset);
  } else {
    writer.writeU8(RswsFrameType.ServerWelcome);
  }
  writer.writeU32(frame.assignedPeerId);
  writer.writeU8(frame.colorSlot);
  writer.writeU32Bytes(frame.missingDelta);
  writer.writeU16(encodedPeers.length);
  for (const p of encodedPeers) {
    writePresenceRecord(writer, p);
  }
  if (hasNonUtcTz) {
    writer.writeI16(tzOffset);
  }
  return writer.bytes;
}

function encodeOpDelta(frame: OpDeltaFrame, maxBytes: number): Uint8Array {
  assertUint8Array(frame.delta, 'delta');
  let flags = 0;
  if (frame.originPeerId !== undefined) {
    assertUintRange(frame.originPeerId, 0, MAX_U32, 'originPeerId');
    flags |= OpDeltaFlags.HasOriginPeerId;
  }
  if (frame.clientSeq !== undefined) {
    assertNonNegativeSafeInt(frame.clientSeq, 'clientSeq');
    flags |= OpDeltaFlags.HasClientSeq;
  }

  const totalBytes =
    1 + // tag
    1 + // flags
    4 + frame.delta.byteLength +
    (frame.originPeerId !== undefined ? 4 : 0) +
    (frame.clientSeq !== undefined ? 8 : 0);

  assertFrameLimit(totalBytes, maxBytes);

  const writer = new BinaryWriter(totalBytes);
  writer.writeU8(RswsFrameType.OpDelta);
  writer.writeU8(flags);
  writer.writeU32Bytes(frame.delta);
  if (frame.originPeerId !== undefined) {
    writer.writeU32(frame.originPeerId);
  }
  if (frame.clientSeq !== undefined) {
    writer.writeU64(BigInt(frame.clientSeq));
  }
  return writer.bytes;
}

function encodePresenceUpdate(frame: PresenceUpdateFrame, maxBytes: number): Uint8Array {
  const prepared = preparePresenceRecord(frame.presence, Boolean(frame.leaving));
  const totalBytes = 1 + prepared.byteLength;
  assertFrameLimit(totalBytes, maxBytes);

  const writer = new BinaryWriter(totalBytes);
  writer.writeU8(RswsFrameType.PresenceUpdate);
  writePresenceRecord(writer, prepared);
  return writer.bytes;
}

function encodeAckCheckpoint(frame: AckCheckpointFrame, maxBytes: number): Uint8Array {
  assertUint8Array(frame.stateVector, 'stateVector');
  let flags = 0;
  if (frame.serverTimestampMs !== undefined) {
    assertNonNegativeSafeInt(frame.serverTimestampMs, 'serverTimestampMs');
    flags |= AckCheckpointFlags.HasServerTimestamp;
  }
  if (frame.ackedClientSeq !== undefined) {
    assertNonNegativeSafeInt(frame.ackedClientSeq, 'ackedClientSeq');
    flags |= AckCheckpointFlags.HasAckedClientSeq;
  }

  const totalBytes =
    1 + // tag
    1 + // flags
    4 + frame.stateVector.byteLength +
    (frame.serverTimestampMs !== undefined ? 8 : 0) +
    (frame.ackedClientSeq !== undefined ? 8 : 0);

  assertFrameLimit(totalBytes, maxBytes);

  const writer = new BinaryWriter(totalBytes);
  writer.writeU8(RswsFrameType.AckCheckpoint);
  writer.writeU8(flags);
  writer.writeU32Bytes(frame.stateVector);
  if (frame.serverTimestampMs !== undefined) {
    writer.writeU64(BigInt(frame.serverTimestampMs));
  }
  if (frame.ackedClientSeq !== undefined) {
    writer.writeU64(BigInt(frame.ackedClientSeq));
  }
  return writer.bytes;
}

function encodeErrorFrame(frame: ErrorFrame, maxBytes: number): Uint8Array {
  assertUintRange(frame.errorCode, 0, MAX_U16, 'errorCode');
  const reasonBytes = encodeU16StringBytes(frame.reason, 'reason');
  if (frame.rejectedClientSeq !== undefined) {
    assertNonNegativeSafeInt(frame.rejectedClientSeq, 'rejectedClientSeq');
    const totalBytes = 1 + 1 + 2 + 2 + reasonBytes.byteLength + 8;
    assertFrameLimit(totalBytes, maxBytes);

    const writer = new BinaryWriter(totalBytes);
    writer.writeU8(ERROR_FRAME_ATTRIBUTED_TAG);
    writer.writeU8(ErrorFrameExtFlags.HasRejectedClientSeq);
    writer.writeU16(frame.errorCode);
    writer.writeU16Bytes(reasonBytes);
    writer.writeU64(BigInt(frame.rejectedClientSeq));
    return writer.bytes;
  }

  const totalBytes = 1 + 2 + 2 + reasonBytes.byteLength;
  assertFrameLimit(totalBytes, maxBytes);

  const writer = new BinaryWriter(totalBytes);
  writer.writeU8(RswsFrameType.ErrorFrame);
  writer.writeU16(frame.errorCode);
  writer.writeU16Bytes(reasonBytes);
  return writer.bytes;
}

/* ============================================================================
 * Decoders
 * ============================================================================ */

function decodeClientHello(reader: BinaryReader): ClientHelloFrame {
  const protocolVersion = reader.readU8();
  if (protocolVersion !== RSWS_PROTOCOL_VERSION) {
    const guidance =
      protocolVersion < RSWS_PROTOCOL_VERSION
        ? 'client update required'
        : 'server update required';
    throw new RswsProtocolError(
      'UNSUPPORTED_PROTOCOL_VERSION',
      `Unsupported RSWS protocol version ${protocolVersion}; expected ${RSWS_PROTOCOL_VERSION} (${guidance}).`,
    );
  }
  const flags = reader.readU8();
  if ((flags & ~CLIENT_HELLO_FLAGS_MASK) !== 0) {
    throw new RswsProtocolError(
      'INVALID_FIELD',
      `Invalid CLIENT_HELLO flags 0x${flags.toString(16).padStart(2, '0')}.`,
    );
  }
  const roomId = reader.readU16String('roomId');
  const authTokenOrPin = reader.readU16String('authTokenOrPin');
  const stateVector = reader.readU32Bytes('stateVector');

  if ((flags & ClientHelloFlags.HasDisplayName) !== 0) {
    const displayName = reader.readU16String('displayName');
    return {
      type: RswsFrameType.ClientHello,
      protocolVersion,
      roomId,
      authTokenOrPin,
      stateVector,
      displayName,
    };
  }

  return {
    type: RswsFrameType.ClientHello,
    protocolVersion,
    roomId,
    authTokenOrPin,
    stateVector,
  };
}

function decodeServerWelcome(reader: BinaryReader): ServerWelcomeFrame {
  const assignedPeerId = reader.readU32();
  const colorSlot = reader.readU8();
  if (colorSlot > MAX_COLOR_SLOT) {
    throw new RswsProtocolError(
      'INVALID_FIELD',
      `SERVER_WELCOME colorSlot ${colorSlot} out of range 0..${MAX_COLOR_SLOT}.`,
    );
  }
  const missingDelta = reader.readU32Bytes('missingDelta');
  const peerCount = reader.readU16();
  const activePeers: SyncPeerPresence[] = [];
  for (let i = 0; i < peerCount; i += 1) {
    const rec = readPresenceRecord(reader);
    activePeers.push(rec.presence);
  }

  return {
    type: RswsFrameType.ServerWelcome,
    assignedPeerId,
    colorSlot,
    missingDelta,
    activePeers,
  };
}

function decodeServerWelcomeExt(reader: BinaryReader): ServerWelcomeFrame {
  const flags = reader.readU8();
  if (flags === 0 || (flags & ~SERVER_WELCOME_EXT_FLAGS_MASK) !== 0) {
    throw new RswsProtocolError(
      'INVALID_FIELD',
      `Invalid extended SERVER_WELCOME flags 0x${flags.toString(16).padStart(2, '0')}.`,
    );
  }
  const base = decodeServerWelcome(reader);
  let roomTimezoneOffsetMinutes: number | undefined;
  if ((flags & ServerWelcomeExtFlags.HasTimezoneOffset) !== 0) {
    const offset = reader.readI16();
    if (
      offset < MIN_ROOM_TIMEZONE_OFFSET_MINUTES ||
      offset > MAX_ROOM_TIMEZONE_OFFSET_MINUTES
    ) {
      throw new RswsProtocolError(
        'INVALID_FIELD',
        `SERVER_WELCOME roomTimezoneOffsetMinutes ${offset} out of range ${MIN_ROOM_TIMEZONE_OFFSET_MINUTES}..${MAX_ROOM_TIMEZONE_OFFSET_MINUTES}.`,
      );
    }
    roomTimezoneOffsetMinutes = offset;
  }
  return {
    ...base,
    ...(roomTimezoneOffsetMinutes !== undefined ? { roomTimezoneOffsetMinutes } : {}),
  };
}

function decodeOpDelta(reader: BinaryReader): OpDeltaFrame {
  const flags = reader.readU8();
  if ((flags & ~OP_DELTA_FLAGS_MASK) !== 0) {
    throw new RswsProtocolError(
      'INVALID_FIELD',
      `Invalid OP_DELTA flags 0x${flags.toString(16).padStart(2, '0')}.`,
    );
  }
  const delta = reader.readU32Bytes('delta');
  let originPeerId: number | undefined;
  let clientSeq: number | undefined;

  if ((flags & OpDeltaFlags.HasOriginPeerId) !== 0) {
    originPeerId = reader.readU32();
  }
  if ((flags & OpDeltaFlags.HasClientSeq) !== 0) {
    const rawSeq = reader.readU64();
    if (rawSeq > MAX_SAFE_BIGINT) {
      throw new RswsProtocolError(
        'INVALID_FIELD',
        `OP_DELTA clientSeq ${rawSeq.toString()} exceeds JS MAX_SAFE_INTEGER.`,
      );
    }
    clientSeq = Number(rawSeq);
  }

  return {
    type: RswsFrameType.OpDelta,
    delta,
    ...(originPeerId !== undefined ? { originPeerId } : {}),
    ...(clientSeq !== undefined ? { clientSeq } : {}),
  };
}

function decodePresenceUpdate(reader: BinaryReader): PresenceUpdateFrame {
  const { presence, leaving } = readPresenceRecord(reader);
  return leaving
    ? { type: RswsFrameType.PresenceUpdate, presence, leaving: true }
    : { type: RswsFrameType.PresenceUpdate, presence };
}

function decodeAckCheckpoint(reader: BinaryReader): AckCheckpointFrame {
  const flags = reader.readU8();
  if ((flags & ~ACK_CHECKPOINT_FLAGS_MASK) !== 0) {
    throw new RswsProtocolError(
      'INVALID_FIELD',
      `Invalid ACK_CHECKPOINT flags 0x${flags.toString(16).padStart(2, '0')}.`,
    );
  }
  const stateVector = reader.readU32Bytes('stateVector');
  let serverTimestampMs: number | undefined;
  let ackedClientSeq: number | undefined;

  if ((flags & AckCheckpointFlags.HasServerTimestamp) !== 0) {
    const rawTs = reader.readU64();
    if (rawTs > MAX_SAFE_BIGINT) {
      throw new RswsProtocolError(
        'INVALID_FIELD',
        `ACK_CHECKPOINT serverTimestampMs ${rawTs.toString()} exceeds JS MAX_SAFE_INTEGER.`,
      );
    }
    serverTimestampMs = Number(rawTs);
  }
  if ((flags & AckCheckpointFlags.HasAckedClientSeq) !== 0) {
    const rawSeq = reader.readU64();
    if (rawSeq > MAX_SAFE_BIGINT) {
      throw new RswsProtocolError(
        'INVALID_FIELD',
        `ACK_CHECKPOINT ackedClientSeq ${rawSeq.toString()} exceeds JS MAX_SAFE_INTEGER.`,
      );
    }
    ackedClientSeq = Number(rawSeq);
  }

  return {
    type: RswsFrameType.AckCheckpoint,
    stateVector,
    ...(serverTimestampMs !== undefined ? { serverTimestampMs } : {}),
    ...(ackedClientSeq !== undefined ? { ackedClientSeq } : {}),
  };
}

function decodeErrorFrame(reader: BinaryReader): ErrorFrame {
  const errorCode = reader.readU16();
  const reason = reader.readU16String('reason');
  return {
    type: RswsFrameType.ErrorFrame,
    errorCode,
    reason,
  };
}

function decodeAttributedErrorFrame(reader: BinaryReader): ErrorFrame {
  const flags = reader.readU8();
  if (flags === 0 || (flags & ~ERROR_FRAME_EXT_FLAGS_MASK) !== 0) {
    throw new RswsProtocolError(
      'INVALID_FIELD',
      `Invalid attributed ERROR_FRAME flags 0x${flags.toString(16).padStart(2, '0')}.`,
    );
  }
  const errorCode = reader.readU16();
  const reason = reader.readU16String('reason');
  let rejectedClientSeq: number | undefined;
  if ((flags & ErrorFrameExtFlags.HasRejectedClientSeq) !== 0) {
    const rawSeq = reader.readU64();
    if (rawSeq > MAX_SAFE_BIGINT) {
      throw new RswsProtocolError(
        'INVALID_FIELD',
        `ERROR_FRAME rejectedClientSeq ${rawSeq.toString()} exceeds JS MAX_SAFE_INTEGER.`,
      );
    }
    rejectedClientSeq = Number(rawSeq);
  }
  return {
    type: RswsFrameType.ErrorFrame,
    errorCode,
    reason,
    ...(rejectedClientSeq !== undefined ? { rejectedClientSeq } : {}),
  };
}

/* ============================================================================
 * Presence Record Helpers
 * ============================================================================ */

interface PreparedPresenceRecord {
  readonly flags: number;
  readonly peerId: number;
  readonly colorSlot: number;
  readonly activeSheetId: number;
  readonly displayNameBytes: Uint8Array;
  readonly cursor?: CellCoord;
  readonly selection?: CellRange;
  readonly stableCursor?: StableCellCoord;
  readonly stableSelection?: StableCellRange;
  readonly byteLength: number;
}

function preparePresenceRecord(
  presence: SyncPeerPresence,
  leaving: boolean,
): PreparedPresenceRecord {
  if (!presence || typeof presence !== 'object') {
    throw new RswsProtocolError('INVALID_FIELD', 'presence must be an object.');
  }
  assertUintRange(presence.peerId, 0, MAX_U32, 'presence.peerId');
  assertUintRange(presence.colorSlot, 0, MAX_COLOR_SLOT, 'presence.colorSlot');
  assertUintRange(presence.activeSheetId, 0, MAX_U16, 'presence.activeSheetId');
  const displayNameBytes = encodeU16StringBytes(presence.displayName, 'presence.displayName');

  const hasVisualCoords = presence.cursor !== undefined || presence.selection !== undefined;
  const hasStableCoords =
    presence.stableCursor !== undefined || presence.stableSelection !== undefined;
  if (hasVisualCoords && hasStableCoords) {
    throw new RswsProtocolError(
      'INVALID_FIELD',
      'PeerPresence cannot mix visual u32 coordinates (cursor/selection) with StableId u64 coordinates (stableCursor/stableSelection) in the same frame.',
    );
  }

  let flags = leaving ? PresenceFlags.IsLeaving : 0;
  let byteLength = 1 + 4 + 1 + 2 + 2 + displayNameBytes.byteLength;

  let cursor: CellCoord | undefined;
  let selection: CellRange | undefined;
  let stableCursor: StableCellCoord | undefined;
  let stableSelection: StableCellRange | undefined;

  if (hasStableCoords) {
    flags |= PresenceFlags.CoordIsStableU64;
    if (presence.stableCursor !== undefined) {
      assertU64BigInt(presence.stableCursor.rowId, 'presence.stableCursor.rowId');
      assertU64BigInt(presence.stableCursor.colId, 'presence.stableCursor.colId');
      flags |= PresenceFlags.HasCursor;
      byteLength += 16;
      stableCursor = presence.stableCursor;
    }
    if (presence.stableSelection !== undefined) {
      assertU64BigInt(presence.stableSelection.startRowId, 'presence.stableSelection.startRowId');
      assertU64BigInt(presence.stableSelection.startColId, 'presence.stableSelection.startColId');
      assertU64BigInt(presence.stableSelection.endRowId, 'presence.stableSelection.endRowId');
      assertU64BigInt(presence.stableSelection.endColId, 'presence.stableSelection.endColId');
      flags |= PresenceFlags.HasSelection;
      byteLength += 32;
      stableSelection = presence.stableSelection;
    }
  } else {
    if (presence.cursor !== undefined) {
      assertUintRange(presence.cursor.row, 0, MAX_U32, 'presence.cursor.row');
      assertUintRange(presence.cursor.col, 0, MAX_U32, 'presence.cursor.col');
      flags |= PresenceFlags.HasCursor;
      byteLength += 8;
      cursor = presence.cursor;
    }

    if (presence.selection !== undefined) {
      assertUintRange(presence.selection.startRow, 0, MAX_U32, 'presence.selection.startRow');
      assertUintRange(presence.selection.startCol, 0, MAX_U32, 'presence.selection.startCol');
      assertUintRange(presence.selection.endRow, 0, MAX_U32, 'presence.selection.endRow');
      assertUintRange(presence.selection.endCol, 0, MAX_U32, 'presence.selection.endCol');
      flags |= PresenceFlags.HasSelection;
      byteLength += 16;
      selection = presence.selection;
    }
  }

  return {
    flags,
    peerId: presence.peerId,
    colorSlot: presence.colorSlot,
    activeSheetId: presence.activeSheetId,
    displayNameBytes,
    ...(cursor !== undefined ? { cursor } : {}),
    ...(selection !== undefined ? { selection } : {}),
    ...(stableCursor !== undefined ? { stableCursor } : {}),
    ...(stableSelection !== undefined ? { stableSelection } : {}),
    byteLength,
  };
}

function writePresenceRecord(writer: BinaryWriter, rec: PreparedPresenceRecord): void {
  writer.writeU8(rec.flags);
  writer.writeU32(rec.peerId);
  writer.writeU8(rec.colorSlot);
  writer.writeU16(rec.activeSheetId);
  writer.writeU16Bytes(rec.displayNameBytes);
  if ((rec.flags & PresenceFlags.CoordIsStableU64) !== 0) {
    if (rec.stableCursor !== undefined) {
      writer.writeU64(rec.stableCursor.rowId);
      writer.writeU64(rec.stableCursor.colId);
    }
    if (rec.stableSelection !== undefined) {
      writer.writeU64(rec.stableSelection.startRowId);
      writer.writeU64(rec.stableSelection.startColId);
      writer.writeU64(rec.stableSelection.endRowId);
      writer.writeU64(rec.stableSelection.endColId);
    }
  } else {
    if (rec.cursor !== undefined) {
      writer.writeU32(rec.cursor.row);
      writer.writeU32(rec.cursor.col);
    }
    if (rec.selection !== undefined) {
      writer.writeU32(rec.selection.startRow);
      writer.writeU32(rec.selection.startCol);
      writer.writeU32(rec.selection.endRow);
      writer.writeU32(rec.selection.endCol);
    }
  }
}

function readPresenceRecord(reader: BinaryReader): {
  readonly presence: SyncPeerPresence;
  readonly leaving: boolean;
} {
  const flags = reader.readU8();
  if ((flags & ~PRESENCE_FLAGS_MASK) !== 0) {
    throw new RswsProtocolError(
      'INVALID_FIELD',
      `Invalid presence flags 0x${flags.toString(16).padStart(2, '0')}.`,
    );
  }
  const peerId = reader.readU32();
  const colorSlot = reader.readU8();
  if (colorSlot > MAX_COLOR_SLOT) {
    throw new RswsProtocolError(
      'INVALID_FIELD',
      `Presence colorSlot ${colorSlot} out of range 0..${MAX_COLOR_SLOT}.`,
    );
  }
  const activeSheetId = reader.readU16();
  const displayName = reader.readU16String('presence.displayName');

  const isStableU64 = (flags & PresenceFlags.CoordIsStableU64) !== 0;
  let cursor: CellCoord | undefined;
  let selection: CellRange | undefined;
  let stableCursor: StableCellCoord | undefined;
  let stableSelection: StableCellRange | undefined;

  if (isStableU64) {
    if ((flags & PresenceFlags.HasCursor) !== 0) {
      const rowId = reader.readU64();
      const colId = reader.readU64();
      stableCursor = { rowId, colId };
    }
    if ((flags & PresenceFlags.HasSelection) !== 0) {
      const startRowId = reader.readU64();
      const startColId = reader.readU64();
      const endRowId = reader.readU64();
      const endColId = reader.readU64();
      stableSelection = { startRowId, startColId, endRowId, endColId };
    }
  } else {
    if ((flags & PresenceFlags.HasCursor) !== 0) {
      const row = reader.readU32();
      const col = reader.readU32();
      cursor = { row, col };
    }

    if ((flags & PresenceFlags.HasSelection) !== 0) {
      const startRow = reader.readU32();
      const startCol = reader.readU32();
      const endRow = reader.readU32();
      const endCol = reader.readU32();
      selection = { startRow, startCol, endRow, endCol };
    }
  }

  const presence: SyncPeerPresence = {
    peerId,
    displayName,
    colorSlot,
    activeSheetId,
    ...(cursor !== undefined ? { cursor } : {}),
    ...(selection !== undefined ? { selection } : {}),
    ...(stableCursor !== undefined ? { stableCursor } : {}),
    ...(stableSelection !== undefined ? { stableSelection } : {}),
  };

  return {
    presence,
    leaving: (flags & PresenceFlags.IsLeaving) !== 0,
  };
}

/* ============================================================================
 * Little-Endian Binary Writer & Reader
 * ============================================================================ */

class BinaryWriter {
  readonly bytes: Uint8Array;
  private readonly view: DataView;
  private offset = 0;

  constructor(byteLength: number) {
    this.bytes = new Uint8Array(byteLength);
    this.view = new DataView(this.bytes.buffer, this.bytes.byteOffset, this.bytes.byteLength);
  }

  writeU8(value: number): void {
    this.view.setUint8(this.offset, value);
    this.offset += 1;
  }

  writeU16(value: number): void {
    this.view.setUint16(this.offset, value, true);
    this.offset += 2;
  }

  writeI16(value: number): void {
    this.view.setInt16(this.offset, value, true);
    this.offset += 2;
  }

  writeU32(value: number): void {
    this.view.setUint32(this.offset, value, true);
    this.offset += 4;
  }

  writeU64(value: bigint): void {
    this.view.setBigUint64(this.offset, value, true);
    this.offset += 8;
  }

  writeU16Bytes(data: Uint8Array): void {
    this.writeU16(data.byteLength);
    this.bytes.set(data, this.offset);
    this.offset += data.byteLength;
  }

  writeU32Bytes(data: Uint8Array): void {
    this.writeU32(data.byteLength);
    this.bytes.set(data, this.offset);
    this.offset += data.byteLength;
  }
}

class BinaryReader {
  private readonly bytes: Uint8Array;
  private readonly view: DataView;
  private offset = 0;

  constructor(bytes: Uint8Array) {
    this.bytes = bytes;
    this.view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  }

  get remaining(): number {
    return this.bytes.byteLength - this.offset;
  }

  private ensure(needed: number, fieldName: string): void {
    if (needed < 0 || needed > this.remaining) {
      throw new RswsProtocolError(
        'TRUNCATED_FRAME',
        `Truncated RSWS frame while reading ${fieldName}: need ${needed} byte(s), only ${this.remaining} remaining.`,
        { byteLength: this.bytes.byteLength },
      );
    }
  }

  readU8(): number {
    this.ensure(1, 'u8');
    const val = this.view.getUint8(this.offset);
    this.offset += 1;
    return val;
  }

  peekU8(): number {
    this.ensure(1, 'u8');
    return this.view.getUint8(this.offset);
  }

  readU16(): number {
    this.ensure(2, 'u16');
    const val = this.view.getUint16(this.offset, true);
    this.offset += 2;
    return val;
  }

  readI16(): number {
    this.ensure(2, 'i16');
    const val = this.view.getInt16(this.offset, true);
    this.offset += 2;
    return val;
  }

  readU32(): number {
    this.ensure(4, 'u32');
    const val = this.view.getUint32(this.offset, true);
    this.offset += 4;
    return val;
  }

  readU64(): bigint {
    this.ensure(8, 'u64');
    const val = this.view.getBigUint64(this.offset, true);
    this.offset += 8;
    return val;
  }

  readU16String(fieldName: string): string {
    const len = this.readU16();
    this.ensure(len, fieldName);
    const slice = this.bytes.subarray(this.offset, this.offset + len);
    this.offset += len;
    try {
      return textDecoder.decode(slice);
    } catch {
      throw new RswsProtocolError(
        'INVALID_UTF8',
        `Invalid UTF-8 byte sequence in RSWS field "${fieldName}".`,
      );
    }
  }

  readU32Bytes(fieldName: string): Uint8Array {
    const len = this.readU32();
    this.ensure(len, fieldName);
    const out = this.bytes.slice(this.offset, this.offset + len);
    this.offset += len;
    return out;
  }
}

/* ============================================================================
 * Validation Helpers
 * ============================================================================ */

function resolveMaxBytes(override?: number): number {
  if (override === undefined) {
    return MAX_RSWS_FRAME_BYTES;
  }
  if (!Number.isInteger(override) || override <= 0 || override > MAX_RSWS_FRAME_BYTES) {
    throw new RswsProtocolError(
      'INVALID_FIELD',
      `maxFrameBytes must be an integer in 1..${MAX_RSWS_FRAME_BYTES}, got ${String(override)}.`,
    );
  }
  return override;
}

function assertFrameLimit(totalBytes: number, maxBytes: number): void {
  if (totalBytes > maxBytes) {
    throw new RswsProtocolError(
      'FRAME_TOO_LARGE',
      `RSWS frame size ${totalBytes} bytes exceeds limit of ${maxBytes} bytes (16 MiB); frame rejected without truncation.`,
      { byteLength: totalBytes, maxBytes },
    );
  }
}

function assertUintRange(value: number, min: number, max: number, name: string): void {
  if (typeof value !== 'number' || !Number.isInteger(value) || value < min || value > max) {
    throw new RswsProtocolError(
      'INVALID_FIELD',
      `Field "${name}" must be an integer in ${min}..${max}, got ${String(value)}.`,
    );
  }
}

function assertNonNegativeSafeInt(value: number, name: string): void {
  if (typeof value !== 'number' || !Number.isSafeInteger(value) || value < 0) {
    throw new RswsProtocolError(
      'INVALID_FIELD',
      `Field "${name}" must be a non-negative safe integer, got ${String(value)}.`,
    );
  }
}

function assertU64BigInt(value: bigint, name: string): void {
  if (typeof value !== 'bigint' || value < 0n || value > MAX_U64) {
    throw new RswsProtocolError(
      'INVALID_FIELD',
      `Field "${name}" must be a u64 bigint in 0n..${MAX_U64.toString()}n, got ${String(value)}.`,
    );
  }
}

function assertUint8Array(value: unknown, name: string): asserts value is Uint8Array {
  if (!(value instanceof Uint8Array)) {
    throw new RswsProtocolError('INVALID_FIELD', `Field "${name}" must be a Uint8Array.`);
  }
}

function encodeU16StringBytes(value: string, name: string): Uint8Array {
  if (typeof value !== 'string') {
    throw new RswsProtocolError('INVALID_FIELD', `Field "${name}" must be a string.`);
  }
  const encoded = textEncoder.encode(value);
  if (encoded.byteLength > MAX_U16) {
    throw new RswsProtocolError(
      'INVALID_FIELD',
      `Field "${name}" UTF-8 length (${encoded.byteLength}) exceeds u16 maximum (${MAX_U16}).`,
    );
  }
  return encoded;
}
