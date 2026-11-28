package com.weeklysync.portal.model;

import java.time.Instant;
import java.util.Map;

public record SheetPayload(
        String publishedBy,
        Instant updatedAt,
        Map<String, SheetRows> sheets
) {}