const { entrypoints } = require("uxp");
const { app, core, action, constants } = require("photoshop");
const { batchPlay } = action;

entrypoints.setup({
  panels: {
    inkBleedPanel: {
      create() {},
      show() {},
      hide() {},
      destroy() {},
    },
  },
});

/**
 * Stable ink-bleed pipeline
 * -------------------------
 * Threshold needs opaque white under the ink or edges stay soft (alpha).
 * 1. Rasterize → flatten onto temp white (never Background)
 * 2. Blur → noise → Threshold
 * 3. Select blacks → Layer Via Copy → delete white slab → Color Overlay
 */

const SOURCE_PREFIX = "Ink Bleed Source — ";
const SOFT_PREFIX = "Ink Bleed Soft — ";
const RESULT_PREFIX = "Ink Bleed — ";

let inkRgb = { r: 26, g: 26, b: 26 };

function $(id) {
  return document.getElementById(id);
}

function setStatus(message, kind) {
  const el = $("status");
  el.textContent = message || "";
  el.classList.remove("error", "ok");
  if (kind) el.classList.add(kind);
}

function rgbToHex(rgb) {
  return (
    "#" +
    [rgb.r, rgb.g, rgb.b]
      .map((n) => Math.round(n).toString(16).padStart(2, "0"))
      .join("")
  );
}

function setInkColorUi(rgb) {
  inkRgb = { r: Math.round(rgb.r), g: Math.round(rgb.g), b: Math.round(rgb.b) };
  const hex = rgbToHex(inkRgb);
  const input = $("inkColor");
  if (input) input.value = hex;
  $("inkColorLabel").textContent = hex;
}

function hexToRgb(hex) {
  const cleaned = hex.replace("#", "").trim();
  const full =
    cleaned.length === 3
      ? cleaned
          .split("")
          .map((c) => c + c)
          .join("")
      : cleaned;
  return {
    r: parseInt(full.slice(0, 2), 16),
    g: parseInt(full.slice(2, 4), 16),
    b: parseInt(full.slice(4, 6), 16),
  };
}

function readParams() {
  return {
    rgb: { ...inkRgb },
    gaussianRadius: Number($("gaussianRadius").value),
    motionDistance: Number($("motionDistance").value),
    motionAngle: Number($("motionAngle").value),
    noiseAmount: Number($("noiseAmount").value),
    thresholdLevel: Number($("thresholdLevel").value),
  };
}

function batchPlayOk(result) {
  if (!result || !result.length) return false;
  return result[0]._obj !== "error";
}

/** Quiet batchPlay — never throws on Photoshop error descriptors. */
async function tryBp(command) {
  try {
    const result = await batchPlay(
      [{ ...command, _options: { dialogOptions: "dontDisplay" } }],
      {}
    );
    return batchPlayOk(result);
  } catch (err) {
    console.warn("batchPlay failed:", command._obj, err.message || err);
    return false;
  }
}

function getDoc() {
  const doc = app.activeDocument;
  if (!doc) throw new Error("Open a document first");
  return doc;
}

function getActiveLayer() {
  const layer = getDoc().activeLayers?.[0];
  if (!layer) throw new Error("Select a layer first");
  return layer;
}

function allLayers() {
  const out = [];
  const stack = [...getDoc().layers];
  while (stack.length) {
    const layer = stack.shift();
    out.push(layer);
    if (layer.layers?.length) stack.push(...layer.layers);
  }
  return out;
}

function findSourceText() {
  return (
    allLayers().find(
      (l) =>
        l.kind === constants.LayerKind.TEXT && l.name.startsWith(SOURCE_PREFIX)
    ) || null
  );
}

function findSoftLayer() {
  return allLayers().find((l) => l.name.startsWith(SOFT_PREFIX)) || null;
}

function findResultLayer() {
  return (
    allLayers().find(
      (l) => l.name.startsWith(RESULT_PREFIX) && !l.name.startsWith(SOFT_PREFIX)
    ) || null
  );
}

function resolveSourceText(preferred) {
  if (
    preferred?.kind === constants.LayerKind.TEXT &&
    preferred.name.startsWith(SOURCE_PREFIX)
  ) {
    return preferred;
  }
  return findSourceText();
}

function stripPrefixes(name) {
  return name
    .replace(new RegExp(`^${SOFT_PREFIX}`), "")
    .replace(new RegExp(`^${RESULT_PREFIX}`), "")
    .replace(new RegExp(`^${SOURCE_PREFIX}`), "");
}

async function selectLayer(layer) {
  await tryBp({
    _obj: "select",
    _target: [{ _ref: "layer", _id: layer.id }],
    makeVisible: false,
  });
}

async function deleteLayer(layer) {
  if (!layer) return;
  try {
    await selectLayer(layer);
    await tryBp({
      _obj: "delete",
      _target: [{ _ref: "layer", _enum: "ordinal", _value: "targetEnum" }],
    });
  } catch (err) {
    console.warn("Delete layer skipped:", err.message || err);
  }
}

async function applyInkColor(layer, rgb) {
  await selectLayer(layer);
  await tryBp({
    _obj: "set",
    _target: [
      { _ref: "property", _property: "layerEffects" },
      { _ref: "layer", _enum: "ordinal", _value: "targetEnum" },
    ],
    to: {
      _obj: "layerEffects",
      scale: { _unit: "percentUnit", _value: 100 },
      solidFill: {
        _obj: "solidFill",
        enabled: true,
        present: true,
        showInDialog: true,
        mode: { _enum: "blendMode", _value: "normal" },
        color: {
          _obj: "RGBColor",
          red: rgb.r,
          grain: rgb.g,
          blue: rgb.b,
        },
        opacity: { _unit: "percentUnit", _value: 100 },
      },
    },
  });
}

async function applyBlurs(layer, params) {
  try {
    if (params.gaussianRadius > 0) {
      await layer.applyGaussianBlur(params.gaussianRadius);
    }
  } catch (err) {
    console.warn("Gaussian blur failed:", err.message || err);
  }

  try {
    if (params.motionDistance > 0) {
      await layer.applyMotionBlur(params.motionAngle, params.motionDistance);
    }
  } catch (err) {
    console.warn("Motion blur failed:", err.message || err);
  }

  // Light cross-blur for less directional smear
  const crossDist = Math.round(params.motionDistance * 0.35);
  if (crossDist > 0) {
    try {
      let crossAngle = params.motionAngle + 90;
      if (crossAngle > 90) crossAngle -= 180;
      await layer.applyMotionBlur(crossAngle, crossDist);
    } catch (err) {
      console.warn("Cross motion blur failed:", err.message || err);
    }
  }
}

async function applyNoise(amount) {
  if (amount <= 0) return;
  const ok = await tryBp({
    _obj: "addNoise",
    noise: { _unit: "percentUnit", _value: amount },
    distribution: { _enum: "distribution", _value: "gaussian" },
    monochromatic: true,
  });
  if (!ok) {
    await tryBp({
      _obj: "addNoise",
      noise: amount,
      distribution: { _enum: "distribution", _value: "gaussian" },
      monochromatic: true,
    });
  }
}

/**
 * Threshold only hard-cuts when pixels sit on opaque white.
 * CharID form ($Thrs) is what ScriptListener records.
 */
async function applyThresholdToPixels(level) {
  const lvl = Math.max(1, Math.min(255, Math.round(level)));

  const attempts = [
    { _obj: "thresholdClassEvent", level: lvl },
    { _obj: "threshold", level: lvl },
    { _obj: "$Thrs", "$Lvl ": lvl },
  ];

  for (const cmd of attempts) {
    if (await tryBp(cmd)) return true;
  }

  const levelsOk = await tryBp({
    _obj: "levels",
    presetKind: { _enum: "presetKindType", _value: "presetKindCustom" },
    adjustment: [
      {
        _obj: "levelsAdjustment",
        channel: { _ref: "channel", _enum: "channel", _value: "composite" },
        input: [Math.max(0, lvl - 1), Math.min(255, lvl)],
      },
    ],
  });
  return levelsOk;
}

/**
 * Flatten rasterized type onto a TEMP white layer (never the document Background).
 * Only merges our two temp layers together.
 */
async function flattenOntoWhite(pixelLayer) {
  const pixelId = pixelLayer.id;

  let white;
  try {
    white = await getDoc().createPixelLayer({ name: "Ink Bleed temp white" });
  } catch (err) {
    console.warn("White layer create failed:", err.message || err);
    return getActiveLayer();
  }

  const whiteId = white.id;

  try {
    // Keep white directly under the ink layer — above Background
    await white.move(pixelLayer, constants.ElementPlacement.PLACEAFTER);
    await selectLayer(white);
    await tryBp({
      _obj: "fill",
      using: { _enum: "fillContents", _value: "white" },
      mode: { _enum: "blendMode", _value: "normal" },
      opacity: { _unit: "percentUnit", _value: 100 },
    });

    // Select ONLY our two temp layers, then merge
    await tryBp({
      _obj: "select",
      _target: [{ _ref: "layer", _id: whiteId }],
      makeVisible: false,
    });
    await tryBp({
      _obj: "select",
      _target: [{ _ref: "layer", _id: pixelId }],
      selectionModifier: {
        _enum: "selectionModifierType",
        _value: "addToSelection",
      },
      makeVisible: false,
    });

    if (await tryBp({ _obj: "mergeLayersNew" })) {
      const merged = getActiveLayer();
      // Guard: never leave the result as the document Background
      if (merged.isBackgroundLayer) {
        try {
          await merged.duplicate();
          return getActiveLayer();
        } catch (_) {
          /* fall through */
        }
      }
      return merged;
    }

    // Fallback merge-down only if white is still the layer beneath (not Background)
    const ink = allLayers().find((l) => l.id === pixelId);
    const whiteStill = allLayers().find((l) => l.id === whiteId);
    if (ink && whiteStill && !whiteStill.isBackgroundLayer) {
      await selectLayer(ink);
      return await ink.merge();
    }

    // Abort flatten rather than touching Background
    await deleteLayer(whiteStill);
    await selectLayer(ink || getActiveLayer());
    return getActiveLayer();
  } catch (err) {
    console.warn("White flatten failed:", err.message || err);
    try {
      await deleteLayer(allLayers().find((l) => l.id === whiteId));
    } catch (_) {
      /* ignore */
    }
    return allLayers().find((l) => l.id === pixelId) || getActiveLayer();
  }
}

async function deselect() {
  try {
    await getDoc().selection.deselect();
  } catch (_) {
    await tryBp({
      _obj: "set",
      _target: [{ _ref: "channel", _property: "selection" }],
      to: { _enum: "ordinal", _value: "none" },
    });
  }
}

async function hasSelection() {
  try {
    return getDoc().selection.bounds != null;
  } catch (_) {
    return false;
  }
}

async function selectionLooksLikeInk() {
  if (!(await hasSelection())) return false;
  try {
    const b = getDoc().selection.bounds;
    const selW = b.right - b.left;
    const selH = b.bottom - b.top;
    return selW > 1 && selH > 1;
  } catch (_) {
    return true;
  }
}

/** Magic-wand all near-white pixels (non-contiguous). */
async function selectNearWhiteByWand(tolerance) {
  const tol = Math.max(1, Math.round(tolerance));
  const attempts = [
    {
      _obj: "set",
      _target: [{ _ref: "channel", _property: "selection" }],
      to: {
        _obj: "point",
        horizontal: { _unit: "pixelsUnit", _value: 2 },
        vertical: { _unit: "pixelsUnit", _value: 2 },
      },
      tolerance: tol,
      antiAlias: true,
      contiguous: false,
      merged: false,
    },
    {
      _obj: "set",
      _target: [{ _ref: "channel", _property: "selection" }],
      to: {
        _obj: "point",
        horizontal: { _unit: "distanceUnit", _value: 2 },
        vertical: { _unit: "distanceUnit", _value: 2 },
      },
      tolerance: tol,
      antiAlias: true,
      contiguous: false,
      merged: false,
    },
  ];
  for (const cmd of attempts) {
    if ((await tryBp(cmd)) && (await hasSelection())) return true;
  }
  return false;
}

async function selectBlacks() {
  const attempts = [
    {
      _obj: "colorRange",
      fuzziness: 0,
      colors: { _enum: "colors", _value: "shadows" },
    },
    {
      _obj: "colorRange",
      fuzziness: 40,
      colors: { _enum: "colors", _value: "shadows" },
    },
    {
      _obj: "colorRange",
      fuzziness: 20,
      minimum: { _obj: "RGBColor", red: 0, grain: 0, blue: 0 },
      maximum: { _obj: "RGBColor", red: 0, grain: 0, blue: 0 },
      colorModel: 0,
    },
  ];
  for (const cmd of attempts) {
    if ((await tryBp(cmd)) && (await selectionLooksLikeInk())) return true;
  }
  // White wand → inverse = ink
  if (await selectNearWhiteByWand(8)) {
    if ((await tryBp({ _obj: "inverse" })) && (await selectionLooksLikeInk())) {
      return true;
    }
  }
  return false;
}

/**
 * Hard ink: while still black-on-white, Layer Via Copy the blacks, delete the white slab,
 * then tint. (Solid-fill-from-selection has crashed PS in this plugin before.)
 */
async function buildHardInk(slabLayer, name, rgb) {
  await selectLayer(slabLayer);
  const slabId = slabLayer.id;

  if (!(await selectBlacks())) {
    await deselect();
    throw new Error("Could not select ink pixels after Threshold");
  }

  if (!(await tryBp({ _obj: "copyToLayer" }))) {
    await deselect();
    throw new Error("Could not lift ink off white");
  }

  await deselect();
  const ink = getActiveLayer();
  if (ink.id === slabId) {
    throw new Error("Ink copy did not create a new layer");
  }
  ink.name = name;
  await applyInkColor(ink, rgb);

  // Delete the white slab underneath — this is what removes the white background
  const leftover = allLayers().find((l) => l.id === slabId);
  if (leftover) {
    await deleteLayer(leftover);
  }
  if (allLayers().find((l) => l.id === slabId)) {
    // Force-delete by id via batchPlay
    await tryBp({
      _obj: "delete",
      _target: [{ _ref: "layer", _id: slabId }],
    });
  }

  await selectLayer(ink);
  return ink;
}

/** After Threshold (black on white), paint blacks with ink color — used for color updates. */
async function recolorBlacks(rgb) {
  const previous = new app.SolidColor();
  previous.rgb.red = app.foregroundColor.rgb.red;
  previous.rgb.green = app.foregroundColor.rgb.green;
  previous.rgb.blue = app.foregroundColor.rgb.blue;

  try {
    const fg = new app.SolidColor();
    fg.rgb.red = rgb.r;
    fg.rgb.green = rgb.g;
    fg.rgb.blue = rgb.b;
    app.foregroundColor = fg;

    // Prefer updating Color Overlay / solid fill
    const layer = getActiveLayer();
    await applyInkColor(layer, rgb);

    // Also try solid color fill layer content
    await tryBp({
      _obj: "set",
      _target: [{ _ref: "contentLayer", _enum: "ordinal", _value: "targetEnum" }],
      to: {
        _obj: "solidColorLayer",
        color: {
          _obj: "RGBColor",
          red: rgb.r,
          grain: rgb.g,
          blue: rgb.b,
        },
      },
    });
  } finally {
    app.foregroundColor = previous;
  }
}

async function cleanupPreviousBleed() {
  await deleteLayer(findResultLayer());
  await deleteLayer(findSoftLayer());
}

async function buildInkBleed(sourceText, params) {
  const baseName = stripPrefixes(sourceText.name);

  await cleanupPreviousBleed();

  await selectLayer(sourceText);
  sourceText.visible = true;

  const workText = await sourceText.duplicate();
  await selectLayer(workText);
  await workText.rasterize(constants.RasterizeType.ENTIRELAYER);

  // Temp white under ink only (never merges into Background)
  let hard = await flattenOntoWhite(getActiveLayer());
  hard = getActiveLayer();
  await applyBlurs(hard, params);

  await selectLayer(hard);
  hard.name = `${RESULT_PREFIX}${baseName}`;

  await applyNoise(params.noiseAmount);
  const thresholded = await applyThresholdToPixels(params.thresholdLevel);
  if (!thresholded) {
    console.warn("Threshold did not apply");
  }

  // Lift blacks while still black-on-white, then delete the white slab
  hard = await buildHardInk(hard, `${RESULT_PREFIX}${baseName}`, params.rgb);

  sourceText.visible = false;
  await selectLayer(hard);
  return hard;
}

async function applyPickedColorToDocument() {
  const hard = findResultLayer();
  if (hard) {
    await selectLayer(hard);
    await recolorBlacks(inkRgb);
  }
}

async function onInkColorInput() {
  setInkColorUi(hexToRgb($("inkColor").value));
}

async function onInkColorChange() {
  setInkColorUi(hexToRgb($("inkColor").value));
  try {
    await core.executeAsModal(applyPickedColorToDocument, {
      commandName: "Update Ink Color",
    });
    setStatus("Color updated", "ok");
  } catch (err) {
    console.error(err);
    setStatus(err.message || String(err), "error");
  }
}

async function applyInkBleed() {
  const params = readParams();
  const layer = getActiveLayer();

  const existingSource = resolveSourceText(layer);
  if (existingSource) {
    await buildInkBleed(existingSource, params);
    return;
  }

  if (layer.kind !== constants.LayerKind.TEXT) {
    throw new Error(
      "Select a text layer to start, or an existing Ink Bleed layer to rebuild"
    );
  }

  try {
    const black = new app.SolidColor();
    black.rgb.red = 0;
    black.rgb.green = 0;
    black.rgb.blue = 0;
    layer.textItem.characterStyle.color = black;
  } catch (err) {
    console.warn("Could not set text color to black:", err.message || err);
  }

  layer.name = `${SOURCE_PREFIX}${stripPrefixes(layer.name)}`;
  await buildInkBleed(layer, params);
}

function bindSlider(id, valueId, format) {
  const input = $(id);
  const label = $(valueId);
  const sync = () => {
    label.textContent = format(Number(input.value));
  };
  input.addEventListener("input", sync);
  sync();
}

function wireUi() {
  setInkColorUi(inkRgb);

  bindSlider("gaussianRadius", "gaussianRadiusVal", (v) => `${v.toFixed(1)} px`);
  bindSlider("motionDistance", "motionDistanceVal", (v) => `${Math.round(v)} px`);
  bindSlider("motionAngle", "motionAngleVal", (v) => `${Math.round(v)}°`);
  bindSlider("noiseAmount", "noiseAmountVal", (v) => `${Math.round(v)}%`);
  bindSlider("thresholdLevel", "thresholdLevelVal", (v) => `${Math.round(v)}`);

  $("inkColor").addEventListener("input", onInkColorInput);
  $("inkColor").addEventListener("change", onInkColorChange);

  async function run(label, fn) {
    setStatus(`${label}…`);
    try {
      await core.executeAsModal(fn, { commandName: label });
      setStatus("Done", "ok");
    } catch (err) {
      console.error(err);
      setStatus(err.message || String(err), "error");
    }
  }

  $("btnApply").addEventListener("click", () => run("Apply Ink Bleed", applyInkBleed));
}

if (document.readyState === "loading") {
  document.addEventListener("DOMContentLoaded", wireUi);
} else {
  wireUi();
}
