# Production workflow

## One ordered content list

Creator requested a simplified single-sheet content list, not multiple tabs: one row per social content item with order, ID, working title, launch slot, platform/format, Static/Motion, visual beat, caption, GPTImage2 prompt, runtime, motion level, model, hook + motion design and model-optimized video prompt. Earlier 26-item BHC master board is archived separately; current v3 calendar adds frames, new artwork count, pillar, smoke flag, pin, image prompt, first-second hook, tool, motion tier, sound, asset refs, status and notes.

Use the latest v3 CSV/XLSX as existing operational plan rather than create a competing calendar. If integrating earlier BHC ideas, deduplicate by story/theme and retain original IDs in cross-reference. Do not assume BHC-014 is v3 #14.

## Asset pipeline

1. Select existing idea/row; establish story purpose, format, hook and payoff. Decide if motion earns its cost.
2. Lock character reference and scene; write GPT Image 2 prompt; render keyframe/static. Check identity, cobalt palette, wax/pastel texture, hands/props, composition and space for typography.
3. For motion, design action and hook first; choose duration per scene (normally 5–9s). Confirm starting and ending states, screen directions, stable geometry, visual continuity, physical contacts, timing and final hold. Use approved first/last frames where helpful; inspect actual assets.
4. Route low motion or controlled medium to Kling when image-to-video is useful. For pure atmosphere, layer movement, lamp flicker, pan/zoom or pose cuts, use After Effects/FFmpeg instead of spending credits when simpler. High chained action or complex narrative motion may use Seedance. V3 explicitly routes some hero gags to edited pose cuts/SFX, not long AI motion. Model choice is scene-dependent.
5. Review actual render for style drift, changing sunglasses/clothes, duplicated objects, morphing limbs, edge flicker, unintended camera movement and missed payoff. Reject incorrect generations rather than treat a prompt as success.
6. Edit exact copy, typography, SFX, VO if required, aspect/crop, loop and caption. Obtain approval before publishing; record published link/time only after verification.

## Seedance — Cinema Worldbuilder Pro 3.0 adapted for BHC

Source method: user-supplied cinema-worldbuilder-pro-30.md. Use mode M1 Narrative, M2 Studio, M3 Action, M4 Performance, M5 Atmospheric as appropriate. For new scene confirm user-named element tags, composition, action, cuts and duration (batch preapproval can cover a list). Prior master board uses @red_panther_ref. Canonical subject references are separate from environment plates. Do not invent an actual attached file/tag or imply a missing reference is attached.

Prompt order: Scene & Mood; Frame Map; Subject Lock per tag; Cross-Frame Rules; Movement; Last Frame; World Plate; Sound Bed; Capture Realism; Camera Capture. Write observable actions, screen directions and exact timing instead of mood-only language; use one main action per shot, lock what remains unchanged, define final composition. Use diegetic sound/no music by default; any captions/VO or music handled per editorial brief in post. Generic FOV anchors: 180°, 107°, 84°, 63°, 47°, 29°, 18°, 12°, 8°; use relevant anchor only if useful and do not force photographic finish. Generic skill suggests 280–400 words single shot, up to 600 multi-shot; project motion routing should keep instructions clear. Maintain illustration identity over photoreal "Capture Realism," skin, bokeh or anamorphic assumptions. Locked camera for keyframe continuity when specified. V3 finale 15–20s is deliberate exception to normal short motion.

## Kling

For low/controlled medium movement, compact prompt: exact supplied first-frame identity, composition and style; visible action/trigger → consequence → ending state; camera behavior; prop/contact lock; final hold. Do not add arbitrary animation to every object. If a physical gag can be achieved with a still and pose cuts, choose the cheaper edit route. Use correct model settings and reference inputs at generation time; no current version/capability claims implied.

## Tracking and approval

Suggested statuses: IDEA / SCRIPT / KEYFRAME DRAFT / KEYFRAME APPROVED / MOTION DRAFT / QC / APPROVED / SCHEDULED / PUBLISHED / HOLD. Separate visual canon from production status. Track source prompt, model, input reference files, output path/version, review feedback and publication evidence. Do not delete earlier takes or change original scripts automatically.

Known existing assets: root reference, avatar, refs/closeup, keyframes KF1–KF5 rounds 1 & 2, v2 contact sheet, posts/01 two prompt files and draft jpg. Those files are inventory, not blanket approval or evidence of a final Reel.
