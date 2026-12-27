"""CostLens — adaptive consumption & cost investigation engine.

Design rule (non-negotiable): Python owns every number. The AI layer only
suggests column mappings, plans the investigation, and writes narrative with
placeholders that Python fills from registered calculations. No financial
figure ever originates from the AI.
"""

ENGINE_VERSION = "1.0"
