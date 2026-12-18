// jhat 2.0 passes its resolved Snapshot to QueryListener.setModel. Replace only
// the HTTP listener in this child JVM, leaving the JDK and its parser untouched.
package com.sun.tools.hat.internal.server;

import com.sun.tools.hat.internal.model.JavaClass;
import com.sun.tools.hat.internal.model.JavaHeapObject;
import com.sun.tools.hat.internal.model.Snapshot;
import java.io.BufferedWriter;
import java.io.IOException;
import java.io.UncheckedIOException;
import java.nio.charset.StandardCharsets;
import java.nio.file.Files;
import java.nio.file.Paths;
import java.nio.file.StandardOpenOption;
import java.util.Enumeration;
import java.util.HashMap;
import java.util.Map;

public final class QueryListener implements Runnable {
    private static final class Stats {
        long count, bytes, largest;
    }

    public QueryListener(int port) {
        if (port != -1) throw new IllegalArgumentException("Offline analysis only");
    }

    public void setModel(Snapshot snapshot) {
        if (snapshot.getUnresolvedObjectsOK()) throw new IllegalStateException("Incomplete snapshot");
        Map<String, Stats> rows = new HashMap<>();
        long classes = 0;
        // getClassesArray() can lose same-name classes loaded by different
        // loaders. Count every object once, using jhat's own sizeof value.
        Enumeration<JavaHeapObject> objects = snapshot.getThings();
        while (objects.hasMoreElements()) {
            JavaHeapObject object = objects.nextElement();
            if (object instanceof JavaClass) classes++;
            String name = object.getClazz().getName();
            int size = object.getSize();
            if (size < 0) throw new IllegalStateException("Invalid object size");
            Stats stats = rows.computeIfAbsent(name, key -> new Stats());
            stats.count++;
            stats.bytes = Math.addExact(stats.bytes, size);
            stats.largest = Math.max(stats.largest, size);
        }

        // Export only aggregates. Never write object values, IDs or stack traces.
        try (BufferedWriter out = Files.newBufferedWriter(Paths.get("histogram.tsv"),
                StandardCharsets.UTF_8, StandardOpenOption.CREATE_NEW)) {
            out.write("JHAT1\t" + snapshot.getRootsArray().length + "\t" + classes + "\t" + rows.size() + "\n");
            for (Map.Entry<String, Stats> row : rows.entrySet()) {
                String name = row.getKey();
                if (name.indexOf('\t') >= 0 || name.indexOf('\n') >= 0 || name.indexOf('\r') >= 0)
                    throw new IOException("Invalid class name");
                Stats s = row.getValue();
                out.write(name + "\t" + s.count + "\t" + s.bytes + "\t" + s.largest + "\n");
            }
        } catch (IOException e) {
            throw new UncheckedIOException(e);
        }
    }

    public void run() { /* jhat starts this thread after setModel. No socket. */ }
}
