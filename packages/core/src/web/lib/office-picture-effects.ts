/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
// Byte-identical to the server's `office_camera_rotations.json` (the PDF
// engines turn text and pictures by the same table).
import cameraTable from "./office-camera-rotations.shared.json";
import type { CSSProperties } from "react";

import { officeTransformedHex } from "./office-color-transform";
import {
  isOfficePictureEffectPreset,
  officePictureEffectPresetCss,
  officePictureEffectPresetParts,
  officePictureEffectPresetShadow,
  type OfficePictureEffectPreset,
} from "./office-picture-effect-presets";
import {
  normalizeOfficeShadowEffect,
  officeShadowCss,
  sameOfficeShadowEffect,
  type OfficeShadowEffect,
} from "./office-shadow-effects";

export const OFFICE_PICTURE_EFFECT_KINDS = [
  // Preset 1-12 first: it replaces the effect list, scene and 3-D shape, and
  // the effects picked over it are drawn and written after it.
  "preset",
  "shadow",
  "reflection",
  "glow",
  "softEdge",
  "bevel",
  "rotation3d",
  // Format Shape > 3-D Format beyond the top bevel (`a:sp3d` but `a:bevelT`,
  
  "format3d",
] as const;
export type OfficePictureEffectKind = (typeof OFFICE_PICTURE_EFFECT_KINDS)[number];

export const OFFICE_GLOW_THEME_SLOTS = [
  "accent1",
  "accent2",
  "accent3",
  "accent4",
  "accent5",
  "accent6",
  "bg1",
  "tx1",
  "bg2",
  "tx2",
] as const;
export type OfficeGlowThemeSlot = (typeof OFFICE_GLOW_THEME_SLOTS)[number];

export interface OfficeGlowEffect {
  /** EMU. */
  readonly radius: number;
  /** The `#rrggbb` drawn (theme colour and transforms applied, alpha not). */
  readonly color: string;
  /** Opacity, DrawingML `a:alpha` (100000 = opaque). */
  readonly alpha: number;
  readonly themeColor?: OfficeGlowThemeSlot;
  readonly satMod?: number;
}
export interface OfficeSoftEdgeEffect {
  readonly radius: number;
}
export interface OfficeReflectionEffect {
  readonly blurRad: number;
  readonly stA: number;
  readonly endA: number;
  readonly endPos: number;
  readonly dist: number;
}
export const OFFICE_BEVEL_PRESETS = [
  "circle",
  "relaxedInset",
  "cross",
  "coolSlant",
  "angle",
  "softRound",
  "convex",
  "slope",
  "divot",
  "riblet",
  "hardEdge",
  "artDeco",
] as const;
export type OfficeBevelPreset = (typeof OFFICE_BEVEL_PRESETS)[number];
export interface OfficeBevelEffect {
  readonly preset: OfficeBevelPreset;
  readonly width: number;
  readonly height: number;
}
export interface OfficeRotation3dEffect {
  /** `ST_PresetCameraType`. */
  readonly camera: string;
  readonly lat?: number;
  readonly lon?: number;
  readonly rev?: number;
  /** 3-D Rotation > Perspective: the field of view the file states
   * (`a:camera@fov`, 60000ths of a degree, 0..180°); absent, the preset's own. */
  readonly fov?: number;
}

/** ST_FOVAngle's top: 180 degrees, in 60000ths. */
export const OFFICE_CAMERA_MAX_FOV = 10_800_000;

/**
 * The field of view a camera draws with, in degrees: its stated one, else
 * the preset's (`OFFICE_CAMERA_ROTATIONS`). Only a perspective camera draws
 * one; PowerPoint offers Perspective on those alone.
 */
export function officeCameraFieldOfView(rotation: OfficeRotation3dEffect): number {
  if (typeof rotation.fov === "number") return rotation.fov / 60_000;
  return OFFICE_CAMERA_ROTATIONS[rotation.camera]?.[3] ?? 45;
}

/** `ST_PresetMaterialType`, PowerPoint's Material gallery and the legacy four. */
export const OFFICE_MATERIAL_PRESETS = [
  "matte",
  "warmMatte",
  "plastic",
  "metal",
  "dkEdge",
  "softEdge",
  "flat",
  "legacyWireframe",
  "powder",
  "clear",
  "softmetal",
  "translucentPowder",
  "legacyMatte",
  "legacyPlastic",
  "legacyMetal",
] as const;
export type OfficeMaterialPreset = (typeof OFFICE_MATERIAL_PRESETS)[number];

 
export const OFFICE_LIGHT_RIGS = [
  "threePt",
  "balanced",
  "soft",
  "harsh",
  "flood",
  "contrasting",
  "morning",
  "sunrise",
  "sunset",
  "chilly",
  "freezing",
  "flat",
  "twoPt",
  "glow",
  "brightRoom",
  "legacyFlat1",
  "legacyFlat2",
  "legacyFlat3",
  "legacyFlat4",
  "legacyNormal1",
  "legacyNormal2",
  "legacyNormal3",
  "legacyNormal4",
  "legacyHarsh1",
  "legacyHarsh2",
  "legacyHarsh3",
  "legacyHarsh4",
] as const;
export type OfficeLightRig = (typeof OFFICE_LIGHT_RIGS)[number];

/** `ST_LightRigDirection`. */
export const OFFICE_LIGHT_DIRECTIONS = ["tl", "t", "tr", "l", "r", "bl", "b", "br"] as const;
export type OfficeLightDirection = (typeof OFFICE_LIGHT_DIRECTIONS)[number];










export interface OfficeFormat3dEffect {
  readonly bottom?: OfficeBevelEffect;
  /** EMU, 1..1584 pt. */
  readonly depth?: { readonly height: number; readonly color?: string };
  /** EMU, 1..1584 pt. */
  readonly contour?: { readonly width: number; readonly color?: string };
  readonly material?: OfficeMaterialPreset;
  /** `angle`: 60000ths of a degree. */
  readonly lighting?: { readonly rig: OfficeLightRig; readonly direction?: OfficeLightDirection; readonly angle?: number };
  /** 3-D Rotation > Distance from ground (`a:sp3d@z`): EMU toward the
   * viewer, -4000..4000 pt; absent is the ground. */
  readonly z?: number;
}

/** Distance from ground's bound either way (PowerPoint's box), EMU. */
export const OFFICE_MAX_DISTANCE_FROM_GROUND = 4000 * 12_700;

export interface OfficePictureEffectValues {
  /** PowerPoint's Preset 1-12 (`lib/office-picture-effect-presets`). */
  readonly preset: OfficePictureEffectPreset;
  readonly shadow: OfficeShadowEffect;
  readonly reflection: OfficeReflectionEffect;
  readonly glow: OfficeGlowEffect;
  readonly softEdge: OfficeSoftEdgeEffect;
  readonly bevel: OfficeBevelEffect;
  readonly rotation3d: OfficeRotation3dEffect;
  readonly format3d: OfficeFormat3dEffect;
}
export type OfficePictureEffects = {
  readonly [K in OfficePictureEffectKind]?: OfficePictureEffectValues[K] | "none";
};

const EMU_PER_PT = 12_700;
const EMU_PER_PX = 9_525;
const MAX = {
  glow: 150 * EMU_PER_PT,
  softEdge: 100 * EMU_PER_PT,
  reflection: 100 * EMU_PER_PT,
  bevel: 1584 * EMU_PER_PT,
};
const DEFAULT_BEVEL = 76_200;

/**
 * `ST_PresetCameraType` without `orthographicFront` (No Rotation), with
 * the rotation PowerPoint reports for each (X, Y, Z degrees and field of
 * view; PowerPoint for Mac, `probe_out.txt`). Legacy cameras are accepted
 * from a file and drawn unrotated.
 */
/**
 * A camera's longitude (`a:rot@lon`, 60000ths of a degree; Format > 3-D
 * Rotation > X Rotation) as the turn the camera table and the hosts' CSS
 * take (`rotateY`, OFFICE_CAMERA_ROTATIONS' x): the other way round. Office
 * shows the right wall of a solid at X 20 degrees (wall-brightness-probe p1,
 * lon 1200000) as under Perspective: Left, whose turn here is -20; its Y
 * (`lat`) is the table's y as it stands (lat 340 and Perspective: Above
 * both show the bottom wall).
 */
export function officeCameraLonTurn(lon: number): number {
  const turn = -lon / 60_000;
  return turn === 0 ? 0 : turn;
}

/**
 * A camera's revolution (`a:rot@rev`, 60000ths of a degree; Format > 3-D
 * Rotation > Z Rotation) as the turn the camera table and the hosts' CSS
 * take (`rotateZ`, OFFICE_CAMERA_ROTATIONS' z): the other way round, as the
 * table's own presets are (Isometric: Top Up, Z 59.7 in PowerPoint's pane,
 * is the table's -60.16). PowerPoint's own PDF of text3d-flip-probe p4
 * (perspectiveFront X 320 Y 10 Z 15): the plain rectangle stands turned the
 * way the one with `rot` 30 stood when Z was taken clockwise (its corners
 * within 2 px of the counter-clockwise turn's).
 */
export function officeCameraRevTurn(rev: number): number {
  const turn = -rev / 60_000;
  return turn === 0 ? 0 : turn;
}

export const OFFICE_CAMERA_ROTATIONS: Readonly<
  Record<string, readonly [x: number, y: number, z: number, fov: number]>
> = cameraTable.cameras as unknown as Record<string, readonly [number, number, number, number]>;
const LEGACY_CAMERA = /^legacy(?:Oblique|Perspective)(?:TopLeft|Top|TopRight|Left|Front|Right|BottomLeft|Bottom|BottomRight)$/;

export function isOfficeCameraPreset(value: unknown): value is string {
  return (
    typeof value === "string" &&
    (Object.prototype.hasOwnProperty.call(OFFICE_CAMERA_ROTATIONS, value) || LEGACY_CAMERA.test(value))
  );
}

// --- galleries ---------------------------------------------------------------

/** Reflection Variations, PowerPoint's order (reflection type 1-9). */
export const OFFICE_REFLECTION_VARIATIONS: readonly {
  readonly id: string;
  readonly value: OfficeReflectionEffect;
}[] = [
  { id: "tightTouching", value: { blurRad: 6350, stA: 52000, endA: 300, endPos: 35000, dist: 0 } },
  { id: "halfTouching", value: { blurRad: 6350, stA: 50000, endA: 300, endPos: 55000, dist: 0 } },
  { id: "fullTouching", value: { blurRad: 6350, stA: 50000, endA: 300, endPos: 90000, dist: 0 } },
  { id: "tight4pt", value: { blurRad: 6350, stA: 50000, endA: 300, endPos: 38500, dist: 50800 } },
  { id: "half4pt", value: { blurRad: 6350, stA: 50000, endA: 300, endPos: 55500, dist: 50800 } },
  { id: "full4pt", value: { blurRad: 6350, stA: 50000, endA: 300, endPos: 90000, dist: 50800 } },
  { id: "tight8pt", value: { blurRad: 6350, stA: 50000, endA: 275, endPos: 40000, dist: 101600 } },
  { id: "half8pt", value: { blurRad: 6350, stA: 50000, endA: 300, endPos: 55500, dist: 101600 } },
  { id: "full8pt", value: { blurRad: 6350, stA: 50000, endA: 295, endPos: 92000, dist: 101600 } },
];

/** Glow Variations: four sizes (points) by Accent 1-6. */
export const OFFICE_GLOW_SIZES_PT = [5, 8, 11, 18] as const;
export const OFFICE_GLOW_ACCENTS = [
  "accent1",
  "accent2",
  "accent3",
  "accent4",
  "accent5",
  "accent6",
] as const;
const GALLERY_GLOW_ALPHA = 40_000;
const GALLERY_GLOW_SAT_MOD = 175_000;

/** One Glow Variations swatch over the deck's accent colour. */
export function officeGlowVariation(
  sizePt: (typeof OFFICE_GLOW_SIZES_PT)[number],
  accent: (typeof OFFICE_GLOW_ACCENTS)[number],
  accentHex: string,
): OfficeGlowEffect {
  return {
    radius: Math.round(sizePt * EMU_PER_PT),
    color: officeTransformedHex(accentHex, [["satMod", GALLERY_GLOW_SAT_MOD]]) ?? accentHex.toLowerCase(),
    alpha: GALLERY_GLOW_ALPHA,
    themeColor: accent,
    satMod: GALLERY_GLOW_SAT_MOD,
  };
}

/** Soft Edge Variations (points), soft edge type 1-6. */
export const OFFICE_SOFT_EDGE_SIZES_PT = [1, 2.5, 5, 10, 25, 50] as const;

export function officeSoftEdgeVariation(sizePt: number): OfficeSoftEdgeEffect {
  return { radius: Math.round(sizePt * EMU_PER_PT) };
}

/** A Bevel gallery pick: the preset at Office's default 6 pt by 6 pt. */
export function officeBevelVariation(preset: OfficeBevelPreset): OfficeBevelEffect {
  return { preset, width: DEFAULT_BEVEL, height: DEFAULT_BEVEL };
}

/**
 * The 3-D Rotation gallery, PowerPoint's sections. Membership is the camera
 * names PowerPoint's own string table carries for the gallery (`Isometric
 * Left Down` ... `Oblique Bottom Right`); `isometricLeftUp`, `obliqueTop` and
 * the like exist in DrawingML but not in the gallery.
 */
export const OFFICE_ROTATION_GALLERY: readonly {
  readonly section: "parallel" | "perspective" | "oblique";
  readonly cameras: readonly string[];
}[] = [
  {
    section: "parallel",
    cameras: [
      "isometricLeftDown",
      "isometricRightUp",
      "isometricTopUp",
      "isometricBottomDown",
      "isometricOffAxis1Left",
      "isometricOffAxis1Right",
      "isometricOffAxis1Top",
      "isometricOffAxis2Left",
      "isometricOffAxis2Right",
      "isometricOffAxis2Top",
    ],
  },
  {
    section: "perspective",
    cameras: [
      "perspectiveFront",
      "perspectiveLeft",
      "perspectiveRight",
      "perspectiveBelow",
      "perspectiveAbove",
      "perspectiveRelaxedModerately",
      "perspectiveRelaxed",
      "perspectiveContrastingLeftFacing",
      "perspectiveContrastingRightFacing",
      "perspectiveHeroicExtremeLeftFacing",
      "perspectiveHeroicExtremeRightFacing",
    ],
  },
  {
    section: "oblique",
    cameras: ["obliqueTopLeft", "obliqueTopRight", "obliqueBottomLeft", "obliqueBottomRight"],
  },
];

// --- the page value ------------------------------------------------------------

function int(value: unknown, low: number, high: number): number | null {
  return typeof value === "number" && Number.isInteger(value) && value >= low && value <= high
    ? value
    : null;
}

function record(value: unknown, required: readonly string[], optional: readonly string[] = []) {
  if (!value || typeof value !== "object" || Array.isArray(value)) return null;
  const keys = Object.keys(value);
  if (!required.every((key) => keys.includes(key))) return null;
  if (keys.some((key) => !required.includes(key) && !optional.includes(key))) return null;
  return value as Record<string, unknown>;
}

function normalizeEffect<K extends OfficePictureEffectKind>(
  kind: K,
  value: unknown,
): OfficePictureEffectValues[K] | "none" | null {
  // A preset is a number; No Presets removes the key (never "none").
  if (kind === "preset") return isOfficePictureEffectPreset(value) ? (value as OfficePictureEffectValues[K]) : null;
  if (value === "none") return "none";
  if (kind === "shadow") {
    return normalizeOfficeShadowEffect(value) as OfficePictureEffectValues[K] | null;
  }
  if (kind === "glow") {
    const raw = record(value, ["radius", "color", "alpha"], ["themeColor", "satMod"]);
    if (!raw) return null;
    const radius = int(raw.radius, 1, MAX.glow);
    const alpha = int(raw.alpha, 0, 100_000);
    const color = typeof raw.color === "string" && /^#[0-9a-fA-F]{6}$/.test(raw.color) ? raw.color.toLowerCase() : null;
    if (radius === null || alpha === null || color === null) return null;
    const glow: { -readonly [P in keyof OfficeGlowEffect]: OfficeGlowEffect[P] } = { radius, color, alpha };
    if ("themeColor" in raw) {
      if (!(OFFICE_GLOW_THEME_SLOTS as readonly unknown[]).includes(raw.themeColor)) return null;
      glow.themeColor = raw.themeColor as OfficeGlowThemeSlot;
    }
    if ("satMod" in raw) {
      const satMod = int(raw.satMod, 0, 1_000_000);
      if (satMod === null || glow.themeColor === undefined) return null;
      glow.satMod = satMod;
    }
    return glow as OfficePictureEffectValues[K];
  }
  if (kind === "softEdge") {
    const raw = record(value, ["radius"]);
    const radius = raw ? int(raw.radius, 1, MAX.softEdge) : null;
    return radius === null ? null : ({ radius } as OfficePictureEffectValues[K]);
  }
  if (kind === "reflection") {
    const raw = record(value, ["blurRad", "stA", "endA", "endPos", "dist"]);
    if (!raw) return null;
    const reflection = {
      blurRad: int(raw.blurRad, 0, MAX.reflection),
      stA: int(raw.stA, 0, 100_000),
      endA: int(raw.endA, 0, 100_000),
      endPos: int(raw.endPos, 0, 100_000),
      dist: int(raw.dist, 0, MAX.reflection),
    };
    return Object.values(reflection).some((number) => number === null)
      ? null
      : (reflection as OfficePictureEffectValues[K]);
  }
  if (kind === "bevel") {
    const raw = record(value, ["preset", "width", "height"]);
    if (!raw || !(OFFICE_BEVEL_PRESETS as readonly unknown[]).includes(raw.preset)) return null;
    const width = int(raw.width, 0, MAX.bevel);
    const height = int(raw.height, 0, MAX.bevel);
    return width === null || height === null
      ? null
      : ({ preset: raw.preset as OfficeBevelPreset, width, height } as OfficePictureEffectValues[K]);
  }
  if (kind === "format3d") {
    const format3d = normalizeOfficeFormat3d(value);
    // Nothing but Office's defaults is no 3-D format (the server refuses `{}`).
    if (format3d && !Object.keys(format3d).length) return "none";
    return format3d as OfficePictureEffectValues[K] | null;
  }
  const raw = record(value, ["camera"], ["lat", "lon", "rev", "fov"]);
  // The front camera turned by its own X / Y / Z (`orthographicFront` with
  // an `a:rot`): a parallel turn, its angles stated (the server's rule).
  const front = raw?.camera === "orthographicFront";
  if (!raw || (!front && !isOfficeCameraPreset(raw.camera))) return null;
  const angles = (["lat", "lon", "rev"] as const).filter((axis) => axis in raw);
  if (angles.length !== 0 && angles.length !== 3) return null;
  if (front && (angles.length !== 3 || angles.every((axis) => !raw[axis]))) return null;
  const rotation: Record<string, unknown> = { camera: raw.camera };
  for (const axis of angles) {
    const angle = int(raw[axis], 0, 21_599_999);
    if (angle === null) return null;
    rotation[axis] = angle;
  }
  if ("fov" in raw) {
    const fov = int(raw.fov, 0, OFFICE_CAMERA_MAX_FOV);
    if (fov === null) return null;
    rotation.fov = fov;
  }
  return rotation as unknown as OfficePictureEffectValues[K];
}

/**
 * A `format3d` value in the server's reading, or null when it is not one.
 * Office's defaults it may state (warm matte, the light from the top, a 0°
 * angle, an empty bottom bevel) are dropped, as the server never reads them,
 * so a value may come out empty (no 3-D format: write "none").
 */
export function normalizeOfficeFormat3d(value: unknown): OfficeFormat3dEffect | null {
  const raw = record(value, [], ["bottom", "depth", "contour", "material", "lighting", "z"]);
  if (!raw) return null;
  const hex = (color: unknown): string | null | undefined =>
    color === undefined ? undefined : typeof color === "string" && /^#[0-9a-fA-F]{6}$/.test(color) ? color.toLowerCase() : null;
  const next: {
    -readonly [P in keyof OfficeFormat3dEffect]: OfficeFormat3dEffect[P];
  } = {};
  if ("bottom" in raw) {
    const bottom = normalizeEffect("bevel", raw.bottom);
    if (!bottom || bottom === "none") return null;
    if (bottom.width > 0 || bottom.height > 0) next.bottom = bottom;
  }
  for (const key of ["depth", "contour"] as const) {
    if (!(key in raw)) continue;
    const size = key === "depth" ? "height" : "width";
    const part = record(raw[key], [size], ["color"]);
    const amount = part ? int(part[size], 0, MAX.bevel) : null;
    const color = part ? hex(part.color) : null;
    if (!part || amount === null || color === null) return null;
    if (amount === 0) continue;
    next[key] = (color === undefined ? { [size]: amount } : { [size]: amount, color }) as never;
  }
  if ("material" in raw) {
    if (!(OFFICE_MATERIAL_PRESETS as readonly unknown[]).includes(raw.material)) return null;
    if (raw.material !== "warmMatte") next.material = raw.material as OfficeMaterialPreset;
  }
  if ("z" in raw) {
    const z = int(raw.z, -OFFICE_MAX_DISTANCE_FROM_GROUND, OFFICE_MAX_DISTANCE_FROM_GROUND);
    if (z === null) return null;
    if (z) next.z = z;
  }
  if ("lighting" in raw) {
    const lighting = record(raw.lighting, ["rig"], ["direction", "angle"]);
    if (!lighting || !(OFFICE_LIGHT_RIGS as readonly unknown[]).includes(lighting.rig)) return null;
    if ("direction" in lighting && !(OFFICE_LIGHT_DIRECTIONS as readonly unknown[]).includes(lighting.direction)) return null;
    const angle = "angle" in lighting ? int(lighting.angle, 0, 21_599_999) : 0;
    if (angle === null) return null;
    const direction = (lighting.direction ?? "t") as OfficeLightDirection;
    if (lighting.rig !== "threePt" || direction !== "t" || angle !== 0) {
      next.lighting = {
        rig: lighting.rig as OfficeLightRig,
        ...(direction !== "t" ? { direction } : {}),
        ...(angle ? { angle } : {}),
      };
    }
  }
  return next;
}

/** The page's `pictureEffects`, or null when absent or not one (the server's rule). */
export function normalizeOfficePictureEffects(value: unknown): OfficePictureEffects | null {
  if (!value || typeof value !== "object" || Array.isArray(value)) return null;
  const keys = Object.keys(value);
  if (!keys.length || keys.some((key) => !(OFFICE_PICTURE_EFFECT_KINDS as readonly string[]).includes(key))) {
    return null;
  }
  const next: Partial<Record<OfficePictureEffectKind, unknown>> = {};
  for (const kind of OFFICE_PICTURE_EFFECT_KINDS) {
    if (!(kind in value)) continue;
    const effect = normalizeEffect(kind, (value as Record<string, unknown>)[kind]);
    if (effect === null) return null;
    next[kind] = effect;
  }
  return next as OfficePictureEffects;
}

/**
 * The effects after one gallery pick: `value` replaces `kind`; `null` is
 * "No <effect>", which removes it -- or states `"none"` when the picture's
 * Picture Style draws that effect, so the style's own goes too. `undefined`
 * when the picture is left with no effects to name.
 */
export function withOfficePictureEffect<K extends OfficePictureEffectKind>(
  current: unknown,
  kind: K,
  value: OfficePictureEffectValues[K] | null,
  styleHasEffect: boolean,
  /**
   * A 3-D pick over a Preset ends it, its remainder kept as separate effects
   * (below). The host whose writer and reader state those (a presentation's
   * picture) asks for it; the others keep the preset as before.
   */
  { presetEndsOn3d = false }: { readonly presetEndsOn3d?: boolean } = {},
): OfficePictureEffects | undefined {
  const base: Partial<Record<OfficePictureEffectKind, unknown>> = {
    ...(normalizeOfficePictureEffects(current) ?? {}),
  };
  if (kind === "preset") {
    // PowerPoint (picture-effect-no-preset.pptx): a Preset brings its own
    // scene, 3-D shape and shadow and keeps the glow, reflection and soft
    // edges picked before it. No Presets removes the scene and the 3-D shape
    // only: the preset's shadow stays, now stated, and so does its line (the
    // block's border fields, left alone here).
    const previous = isOfficePictureEffectPreset(base.preset) ? base.preset : undefined;
    delete base.preset;
    delete base.bevel;
    delete base.rotation3d;
    delete base.format3d;
    if (value !== null) {
      delete base.shadow;
      return { preset: value as OfficePictureEffectPreset, ...base } as OfficePictureEffects;
    }
    const presetShadow = previous !== undefined ? officePictureEffectPresetShadow(previous) : undefined;
    if (base.shadow === undefined && presetShadow) base.shadow = presetShadow;
    return Object.keys(base).length ? (base as OfficePictureEffects) : undefined;
  }
  const preset = isOfficePictureEffectPreset(base.preset) ? base.preset : undefined;
  if (presetEndsOn3d && preset !== undefined && value !== null && (kind === "bevel" || kind === "rotation3d" || kind === "format3d")) {
    // A Bevel, 3-D Rotation or 3-D Format picked over a Preset replaces part
    // of its 3-D: the picture is no longer that preset (the server's
    // `match_picture_effect_preset`; PowerPoint's gallery checks none). What
    // is left of it stays as the effects it is -- its scene's light and
    // material, the bevel or camera not picked, its shadow where none was
    
    // shp2049: Preset 5, then Bevel Divot and a perspective rotation, kept
    // "Preset 5" on the page; the reopened file had metal / contrasting and
    // no preset).
    const parts = officePictureEffectPresetParts(preset);
    delete base.preset;
    if (base.shadow === undefined) {
      const presetShadow = officePictureEffectPresetShadow(preset);
      if (presetShadow) base.shadow = presetShadow;
    }
    if (base.bevel === undefined) base.bevel = parts.bevel;
    if (base.rotation3d === undefined && parts.rotation3d) base.rotation3d = parts.rotation3d;
    if (base.format3d === undefined) base.format3d = parts.format3d;
  }
  if (value !== null) base[kind] = value;
  // A 3-D format the page does not state is the file's (the server keeps it):
  // taking it off states "none".
  else if (styleHasEffect || kind === "format3d") base[kind] = "none";
  else delete base[kind];
  return Object.keys(base).length ? (base as OfficePictureEffects) : undefined;
}

/** Whether two effect values are the same pick (the menu's checked state). */
export function sameOfficePictureEffect(left: unknown, right: unknown): boolean {
  if (normalizeOfficeShadowEffect(left) && normalizeOfficeShadowEffect(right)) {
    return sameOfficeShadowEffect(left, right);
  }
  if (!left || !right || typeof left !== "object" || typeof right !== "object") return left === right;
  const a = left as Record<string, unknown>;
  const b = right as Record<string, unknown>;
  const keys = new Set([...Object.keys(a), ...Object.keys(b)]);
  for (const key of keys) {
    // The glow's drawn colour follows the deck theme; its reference is the pick.
    if (key === "color" && a.themeColor !== undefined && a.themeColor === b.themeColor) continue;
    if (a[key] !== b[key]) return false;
  }
  return true;
}

// --- rendering ----------------------------------------------------------------

function rgba(hex: string, alpha: number): string {
  const value = Number.parseInt(hex.slice(1), 16);
  return `rgb(${(value >> 16) & 255} ${(value >> 8) & 255} ${value & 255} / ${Math.round(alpha / 1000) / 100})`;
}

function px(emu: number): number {
  return Math.round((emu / EMU_PER_PX) * 100) / 100;
}

// Office's camera distance (absolute, whatever the size): its own module, so
// the picture presets' camera reads it without importing this one.
import { OFFICE_CAMERA_DISTANCE_EMU_AT_45, officeCameraEyePx } from "./office-camera-distance";
export { OFFICE_CAMERA_DISTANCE_EMU_AT_45, officeCameraEyePx };

/**
 * How far a picture's Soft Edges ramp in from each side, in px: the radius,
 * at most half the picture's shorter side.
 */
export function officeSoftEdgeRampPx(radiusEmu: number, size: { readonly width: number; readonly height: number }): number {
  return Math.max(0, Math.min(px(radiusEmu), size.width / 2, size.height / 2));
}












export const OFFICE_SOFT_EDGE_INSET = 0.9;
export const OFFICE_SOFT_EDGE_SIGMA = 1 / 3;

/** The standard normal distribution (Abramowitz & Stegun 26.2.17, error below 7.5e-8). */
function normalCdf(z: number): number {
  const t = 1 / (1 + 0.2316419 * Math.abs(z));
  const tail = 0.3989422804014327 * Math.exp((-z * z) / 2) * t * (0.31938153 + t * (-0.356563782 + t * (1.781477937 + t * (-1.821255978 + t * 1.330274429))));
  return z >= 0 ? 1 - tail : tail;
}

/**
 * The Soft Edges alpha `x` px into a side `length` px long, both of its edges
 * fading by `radiusPx` (the drawn-in span blurred: exact for a rectangle).
 */
export function officeSoftEdgeAlpha(x: number, length: number, radiusPx: number): number {
  if (!(radiusPx > 0)) return 1;
  const inset = OFFICE_SOFT_EDGE_INSET * radiusPx;
  const sigma = OFFICE_SOFT_EDGE_SIGMA * radiusPx;
  return Math.max(0, Math.min(1, normalCdf((x - inset) / sigma) - normalCdf((x - (length - inset)) / sigma)));
}

/** The fade across one side as gradient stops (offset as a share of the side, alpha), both edges, in order. */
function softEdgeStops(length: number, radiusPx: number): (readonly [number, number])[] {
  const side = Math.max(1, length);
  const reach = Math.min(side / 2, (OFFICE_SOFT_EDGE_INSET + 3 * OFFICE_SOFT_EDGE_SIGMA) * radiusPx);
  const steps = 16;
  const near: number[] = [];
  for (let step = 0; step <= steps; step += 1) near.push((reach * step) / steps);
  const at = [...near, ...near.slice().reverse().map((x) => side - x)].filter((x, index, all) => index === 0 || x > all[index - 1] + 1e-6);
  return at.map((x) => [x / side, Math.round(officeSoftEdgeAlpha(x, side, radiusPx) * 10_000) / 10_000] as const);
}

/**
 * Soft Edges as a CSS mask over a picture `size` px: PowerPoint's fade
 * (`officeSoftEdgeAlpha`) in from every side, `rampPx` the radius.
 */
export function officeSoftEdgeMaskCss(rampPx: number, size: { readonly width: number; readonly height: number }): CSSProperties {
  const gradient = (direction: string, length: number) =>
    `linear-gradient(${direction}, ${softEdgeStops(length, rampPx).map(([offset, alpha]) => `rgb(0 0 0 / ${alpha}) ${(offset * 100).toFixed(3)}%`).join(", ")})`;
  const mask = `${gradient("to right", size.width)}, ${gradient("to bottom", size.height)}`;
  return { maskImage: mask, WebkitMaskImage: mask, maskComposite: "intersect", WebkitMaskComposite: "source-in" };
}

/**
 * The same Soft Edges fade as an image for an SVG filter's `feImage` (an
 * element that cannot hold the masked layer inside it -- a Docs `<img>` --
 * keeps its soft edges in its filter, which its reflection mirrors, where a
 * mask would hide the reflection).
 */
export function officeSoftEdgeMaskImage(size: { readonly width: number; readonly height: number }, rampPx: number): string {
  const stops = (length: number) =>
    softEdgeStops(length, rampPx).map(([offset, alpha]) => `<stop offset="${offset.toFixed(5)}" stop-color="#fff" stop-opacity="${alpha}"/>`).join("");
  const svg =
    `<svg xmlns="http://www.w3.org/2000/svg" width="${Math.max(1, Math.round(size.width))}" height="${Math.max(1, Math.round(size.height))}" preserveAspectRatio="none">` +
    `<defs><linearGradient id="x" x2="1">${stops(size.width)}</linearGradient>` +
    `<linearGradient id="y" x2="0" y2="1">${stops(size.height)}</linearGradient>` +
    `<mask id="m"><rect width="100%" height="100%" fill="url(#y)"/></mask></defs>` +
    `<rect width="100%" height="100%" fill="url(#x)" mask="url(#m)"/></svg>`;
  return `data:image/svg+xml,${encodeURIComponent(svg)}`;
}

export interface OfficePictureEffectsCss {
  /** On a wrapper around the picture: glow, reflection, 3-D rotation, an outer shadow. */
  readonly wrapper: CSSProperties;
  /**
   * Soft edges, on a layer INSIDE the wrapper that draws the picture: a mask
   * on the wrapper itself would also take away the reflection and the glow it
   * draws outside its box (Word and PowerPoint show a soft-edged picture's
   * reflection, softened as the picture is).
   */
  readonly softEdge?: CSSProperties;
  /** An overlay over the picture for the bevel's lit and shaded rims, if any. */
  readonly bevel?: CSSProperties;
  /** A layer under the picture for a perspective shadow, if any. */
  readonly shadowUnder?: CSSProperties;
  /** An overlay over the picture for an inner shadow, if any. */
  readonly shadowOver?: CSSProperties;
}

/**
 * The picture's effects on the canvas, approximated with CSS: a glow is a
 * soft halo in its colour and opacity, a reflection a faded mirror image
 * below (its offset, start/end opacity and length), soft edges an alpha ramp
 * as wide as the radius, a bevel lit and shaded rims, and 3-D rotation the
 * camera's measured X/Y/Z rotation (perspective cameras with their field of
 * view). `size` is the picture's frame in px.
 */
/**
 * `x y blur 0px color` (an outer box shadow with no spread) as the
 * `drop-shadow()` that draws the same shadow from the picture's own alpha;
 * null when it has a spread, which a drop shadow cannot state.
 */
function dropShadowOf(boxShadow: string): string | null {
  const match = /^(-?[\d.]+px) (-?[\d.]+px) ([\d.]+px) (-?[\d.]+)px (.+)$/.exec(boxShadow.trim());
  if (!match || Number(match[4]) !== 0) return null;
  return `drop-shadow(${match[1]} ${match[2]} ${match[3]} ${match[5]})`;
}

export function officePictureEffectsCss(
  value: unknown,
  size: { readonly width: number; readonly height: number },
  options: {
    readonly scale?: number;
    /** The Gaussian deviation an outer shadow's blur radius draws, per unit of it (PowerPoint's: `POWERPOINT_SHADOW_BLUR_DEVIATION`). */
    readonly shadowBlurDeviation?: number;
    /** An evenly scaled outer shadow is scaled about its alignment point (`officeShadowCss`'s `evenScaleUnder`: a slide's picture). */
    readonly evenScaleShadowUnder?: boolean;
  } = {},
): OfficePictureEffectsCss | null {
  const effects = normalizeOfficePictureEffects(value);
  if (!effects) return null;
  // A Preset draws first; the effects picked over it add to it (a Shadow
  // picked over it replaces the preset's own).
  const preset =
    typeof effects.preset === "number"
      ? officePictureEffectPresetCss(effects.preset, size, {
          scale: options.scale,
          shadow: effects.shadow === undefined,
        })
      : null;
  const wrapper: CSSProperties = { ...(preset?.wrapper ?? {}) };
  const filters: string[] = preset?.wrapper.filter ? [String(preset.wrapper.filter)] : [];
  const glow = effects.glow;
  if (glow && glow !== "none") {
    const blur = Math.max(0.5, px(glow.radius) / 2);
    const color = rgba(glow.color, glow.alpha);
    filters.push(`drop-shadow(0 0 ${blur}px ${color})`, `drop-shadow(0 0 ${blur}px ${color})`);
  }
  const shadow = effects.shadow && effects.shadow !== "none"
    ? officeShadowCss(effects.shadow, size, {
        ...(options.shadowBlurDeviation === undefined ? {} : { blurDeviation: options.shadowBlurDeviation }),
        ...(options.evenScaleShadowUnder ? { evenScaleUnder: true } : {}),
      })
    : null;
  // An outer shadow of the picture's own size follows what the picture draws,
  // as PowerPoint's does: its transparent pixels cast none, its see-through
  // ones (Transparency) a lighter one, and the shadow shows through them.
  
  
  // land PowerPoint draws grey over its shadow, drawn white).
  const alphaShadow = shadow?.boxShadow ? dropShadowOf(shadow.boxShadow) : null;
  if (alphaShadow) filters.push(alphaShadow);
  if (filters.length) wrapper.filter = filters.join(" ");
  if (shadow?.boxShadow && !alphaShadow) {
    wrapper.boxShadow = [preset?.wrapper.boxShadow, shadow.boxShadow].filter(Boolean).join(", ");
  }
  // The layer under the picture draws behind it, not behind the slide.
  if (shadow?.under) wrapper.isolation = "isolate";
  const reflection = effects.reflection;
  if (reflection && reflection !== "none") {
    const start = 100 - reflection.endPos / 1000;
    wrapper.WebkitBoxReflect =
      `below ${px(reflection.dist)}px linear-gradient(to bottom, transparent ${start}%, ` +
      `rgb(0 0 0 / ${reflection.endA / 100_000}) ${start}%, rgb(0 0 0 / ${reflection.stA / 100_000}) 100%)`;
  }
  const softEdge = effects.softEdge;
  const softEdgeCss =
    softEdge && softEdge !== "none" ? officeSoftEdgeMaskCss(officeSoftEdgeRampPx(softEdge.radius, size), size) : undefined;
  const rotation = effects.rotation3d;
  if (rotation && rotation !== "none") {
    const [cameraX, cameraY, cameraZ] = OFFICE_CAMERA_ROTATIONS[rotation.camera] ?? [0, 0, 0, 45];
    // Format Picture > 3-D Rotation's X / Y / Z (`a:rot` on the camera)
    // override the camera's own, as on a shape (office-shape-effects-paint).
    const x = typeof rotation.lon === "number" ? officeCameraLonTurn(rotation.lon) : cameraX;
    const y = typeof rotation.lat === "number" ? rotation.lat / 60_000 : cameraY;
    const z = typeof rotation.rev === "number" ? officeCameraRevTurn(rotation.rev) : cameraZ;
    const perspective = rotation.camera.startsWith("perspective")
      ? `perspective(${officeCameraEyePx(size, officeCameraFieldOfView(rotation))}px) `
      : "";
    if (x || y || z) {
      wrapper.transform = `${perspective}rotateZ(${z}deg) rotateX(${-y}deg) rotateY(${x}deg)`;
    }
  }
  const bevel = effects.bevel;
  const bevelCss: CSSProperties | undefined =
    bevel && bevel !== "none" && (bevel.width > 0 || bevel.height > 0)
      ? (() => {
          const rim = Math.max(1, Math.min(px(bevel.width), size.width / 4, size.height / 4));
          return {
            position: "absolute",
            inset: 0,
            pointerEvents: "none",
            boxShadow: `inset ${rim / 2}px ${rim / 2}px ${rim}px rgb(255 255 255 / 0.55), inset ${-rim / 2}px ${-rim / 2}px ${rim}px rgb(0 0 0 / 0.35)`,
          };
        })()
      : undefined;
  const rim = bevelCss ?? preset?.bevel;
  const under = shadow?.under ?? preset?.shadowUnder;
  const over = shadow?.over ?? preset?.shadowOver;
  if (!Object.keys(wrapper).length && !rim && !under && !over && !softEdgeCss) return null;
  return {
    wrapper,
    ...(softEdgeCss ? { softEdge: softEdgeCss } : {}),
    ...(rim ? { bevel: rim } : {}),
    ...(under ? { shadowUnder: under } : {}),
    ...(over ? { shadowOver: over } : {}),
  };
}
