package com.weeklysync.portal.service;

import com.weeklysync.portal.model.SheetRow;
import com.weeklysync.portal.model.SheetRows;
import net.sf.mpxj.Duration;
import net.sf.mpxj.ProjectFile;
import net.sf.mpxj.Task;
import net.sf.mpxj.TimeUnit;
import net.sf.mpxj.reader.UniversalProjectReader;
import org.springframework.stereotype.Service;
import org.springframework.web.multipart.MultipartFile;

import java.io.InputStream;
import java.time.DayOfWeek;
import java.time.LocalDate;
import java.time.LocalDateTime;
import java.time.format.DateTimeFormatter;
import java.util.LinkedHashMap;
import java.util.Locale;
import java.util.Map;

@Service
public class MppParserService {

    private static final DateTimeFormatter MS_DATE_FMT =
            DateTimeFormatter.ofPattern("EEE M/d/yy", Locale.ENGLISH);

    public Map<String, SheetRows> parseMppFile(MultipartFile file) throws Exception {
        String originalName = file.getOriginalFilename() != null ? file.getOriginalFilename() : "Project_Schedule.mpp";
        String tabName = originalName
                .replaceAll("(?i)\\.(mpp|xml)$", "")
                .replaceAll("^\\$+\\s*", "")
                .replaceAll("[\\\\/?*\\[\\]:]", " ")
                .trim();
        if (tabName.isEmpty()) {
            tabName = "MS Project Schedule";
        }
        if (tabName.length() > 31) {
            tabName = tabName.substring(0, 31).trim();
        }

        UniversalProjectReader reader = new UniversalProjectReader();
        ProjectFile project;
        try (InputStream is = file.getInputStream()) {
            project = reader.read(is);
        }

        SheetRows rows = new SheetRows();
        LocalDate today = LocalDate.now();

        for (Task task : project.getTasks()) {
            if (task == null) continue;
            Integer id = task.getID();
            String rawName = task.getName();
            if ((id != null && id == 0) || rawName == null || rawName.isBlank()) {
                continue;
            }

            String wbs = task.getWBS();
            String displayName = (wbs != null && !wbs.isBlank() && !rawName.trim().startsWith(wbs.trim()))
                    ? wbs.trim() + " " + rawName.trim()
                    : rawName.trim();

            double durationDays = extractDurationDays(task.getDuration());
            LocalDateTime startDt = task.getStart();
            LocalDateTime finishDt = task.getFinish();

            String startStr = startDt != null ? startDt.toLocalDate().format(MS_DATE_FMT) : "";
            String finishStr = finishDt != null ? finishDt.toLocalDate().format(MS_DATE_FMT) : "";

            Number pctCompleteNum = task.getPercentageComplete();
            double actualPct = pctCompleteNum != null ? Math.round(pctCompleteNum.doubleValue() * 100.0) / 100.0 : 0.0;
            double plannedPct = computePlannedPct(startDt, finishDt, today);

            SheetRow row = new SheetRow();
            row.put("Task Name", displayName);
            row.put("Duration", formatCleanNumber(durationDays));
            row.put("Start", startStr);
            row.put("Finish", finishStr);
            row.put("% Compl", formatCleanNumber(actualPct));
            row.put("%Plan complete", formatCleanNumber(plannedPct));
            rows.add(row);
        }

        Map<String, SheetRows> result = new LinkedHashMap<>();
        result.put(tabName, rows);
        return result;
    }

    private double extractDurationDays(Duration dur) {
        if (dur == null) return 0.0;
        if (dur.getUnits() == TimeUnit.DAYS || dur.getUnits() == TimeUnit.ELAPSED_DAYS) {
            return Math.round(dur.getDuration() * 100.0) / 100.0;
        }
        if (dur.getUnits() == TimeUnit.HOURS || dur.getUnits() == TimeUnit.ELAPSED_HOURS) {
            return Math.round((dur.getDuration() / 8.0) * 100.0) / 100.0;
        }
        if (dur.getUnits() == TimeUnit.WEEKS || dur.getUnits() == TimeUnit.ELAPSED_WEEKS) {
            return Math.round((dur.getDuration() * 5.0) * 100.0) / 100.0;
        }
        return Math.round(dur.getDuration() * 100.0) / 100.0;
    }

    private double computePlannedPct(LocalDateTime startDt, LocalDateTime finishDt, LocalDate today) {
        if (startDt == null || finishDt == null) return 0.0;
        LocalDate s = startDt.toLocalDate();
        LocalDate f = finishDt.toLocalDate();
        if (f.isBefore(s)) return 0.0;
        if (today.isBefore(s)) return 0.0;
        if (!today.isBefore(f)) return 100.0;

        long totalWorkDays = Math.max(1L, countWorkDays(s, f));
        long elapsedWorkDays = countWorkDays(s, today);
        double pct = ((double) elapsedWorkDays / (double) totalWorkDays) * 100.0;
        return Math.round(pct * 100.0) / 100.0;
    }

    private long countWorkDays(LocalDate start, LocalDate end) {
        long count = 0;
        LocalDate cur = start;
        while (!cur.isAfter(end)) {
            DayOfWeek dow = cur.getDayOfWeek();
            if (dow != DayOfWeek.SATURDAY && dow != DayOfWeek.SUNDAY) {
                count++;
            }
            cur = cur.plusDays(1);
        }
        return count;
    }

    private String formatCleanNumber(double val) {
        if (val == Math.floor(val)) {
            return String.valueOf((long) val);
        }
        return String.valueOf(val);
    }
}
```[cite: 15]

<Steps>
  <Step subtitle="1 min" title="Replace MppParserService.java">
    Overwrite `src/main/java/com/weeklysync/portal/service/MppParserService.java` with the full code above[cite: 40].
    *Verification:* Lines 31–33 use `\\` inside `replaceAll(...)` with no single-backslash regex escapes[cite: 15, 40].
  </Step>
  <Step subtitle="2 min" title="Commit, Push, and Redeploy on Render">
    Commit and push `MppParserService.java` to `main`, then trigger or wait for the `cbs-upgrade` deploy on Render.
    *Verification:* `maven-compiler-plugin` finishes without `illegal escape character` and the service enters **Live** status[cite: 40].
  </Step>
  <Step subtitle="1 min" title="Upload Your .mpp File">
    Open `cbs-portal.onrender.com` and upload your `.mpp` file[cite: 26].
    *Verification:* A new sheet tab appears with your project schedule rows instead of an error alert[cite: 26, 35].
  </Step>
</Steps>
