# Reporting a trial

Copy the shape of [the Access example](../reports/access-orders.json). Use one UTF-8 JSON object per trial. Every field is a nonempty string up to 1600 characters. Keep a stable lowercase task ID of up to 80 letters, digits and hyphens. Use the existing software label exactly when extending a task.

Record software, task, title, method, version, platform, tested_at (ISO 8601 with offset), acceptance, observed, steps and status. Use passed for a completed check, partial for limited evidence, failed for unmet criteria and blocked for missing prerequisites. Include known limitations in observed. Keep synthetic inputs and meaningful output values. Do not include account names, secrets, private paths, raw logs or personal data.

The validator checks shape, not truth. Local reports are saved under CAN_AI_DO_HOME or ~/.can-ai-do. Repeat imports of identical reports are deduplicated. To share a summary use `export TASK new.json`, manually review it and send only the reviewed file.
