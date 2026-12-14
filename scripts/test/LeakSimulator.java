import java.io.File;
import java.io.FileOutputStream;
import java.io.InputStream;
import java.nio.ByteBuffer;
import java.nio.charset.StandardCharsets;
import java.util.ArrayList;
import java.util.HashMap;
import java.util.List;
import java.util.Map;
import java.util.concurrent.ConcurrentHashMap;
import java.util.concurrent.CountDownLatch;

/**
 * OpenJDK 21 + JBoss EAP 8.1.9 WAR メモリリーク検証シミュレータ。
 *
 * 以下の実務的リークパターンを再現し、Before / During / After の 3 時点で
 * 本物の OpenJDK 21 `jcmd <pid> GC.heap_dump` (.hprof) と
 * `jcmd <pid> GC.class_histogram` (.txt) を出力します。
 *
 *  1. WAR 静的キャッシュリーク (Static ConcurrentHashMap -> OrderReportDto -> byte[])
 *  2. Undertow ワーカースレッド ("default task-*") 上の ThreadLocal.remove() 漏れ
 *  3. Undertow HTTP Session 肥大化 (InMemorySessionManager$SessionImpl 模擬)
 *  4. 同一 WAR ("deployment.order-app.war") の重複 ModuleClassLoader リーク模擬
 *  5. DirectByteBuffer オフヒープ確保 (ECS OOMKill リスク検知テスト)
 *  6. 正常な一過性トラフィック負荷 (During で急増し After で完全GC解放 → 誤検知しない検証用)
 */
public class LeakSimulator {

    // =========================================================================
    // Simulated JBoss EAP 8.1.9 ModuleClassLoader & Module (exact field names!)
    // =========================================================================
    public static class SimulatedModule {
        public final String name;
        public SimulatedModule(String name) { this.name = name; }
    }

    // Subclass loader loaded with custom class so we can simulate WAR ClassLoader
    public static class CustomWarClassLoader extends ClassLoader {
        public final Object module;
        public CustomWarClassLoader(ClassLoader parent, Object module) {
            super(parent);
            this.module = module;
        }
    }

    // =========================================================================
    // Simulated WAR Application Classes
    // =========================================================================
    public static class OrderReportDto {
        public final String orderId;
        public final byte[] pdfPayload;
        public final String customerNote;

        public OrderReportDto(String orderId, int payloadBytes) {
            this.orderId = orderId;
            this.pdfPayload = new byte[payloadBytes];
            this.pdfPayload[0] = (byte) (orderId.hashCode() & 0xFF);
            this.customerNote = "Order report payload for " + orderId;
        }
    }

    public static class OrderReportCache {
        // #1 Classic WAR Static Cache Leak (unbounded ConcurrentHashMap)
        public static final ConcurrentHashMap<String, OrderReportDto> REPORT_CACHE = new ConcurrentHashMap<>();
    }

    public static class RequestAuditContext {
        public final String traceId;
        public final byte[] rawRequestBody;
        public final List<String> auditEvents = new ArrayList<>();

        public RequestAuditContext(String traceId, int bodySize) {
            this.traceId = traceId;
            this.rawRequestBody = new byte[bodySize];
            for (int i = 0; i < 10; i++) {
                this.auditEvents.add("event-" + traceId + "-" + i);
            }
        }
    }

    public static class AuditContextHolder {
        public static final ThreadLocal<RequestAuditContext> CURRENT = new ThreadLocal<>();
    }

    public static class TemporaryOrderBatch {
        public final byte[] workBuffer;
        public TemporaryOrderBatch(int size) {
            this.workBuffer = new byte[size];
        }
    }

    // Keep strong references for simulation phases
    private static List<TemporaryOrderBatch> transientDuringLoad = new ArrayList<>();
    private static final List<ByteBuffer> directBuffers = new ArrayList<>();
    private static final List<Object> leakedLoaders = new ArrayList<>();
    private static final List<Thread> workerThreads = new ArrayList<>();
    private static final CountDownLatch stopWorkers = new CountDownLatch(1);

    // Dynamically define real org.jboss.modules.Module & ModuleClassLoader if needed?
    // Even simpler: use helper classes in separate files compiled alongside LeakSimulator!

    public static void main(String[] args) throws Exception {
        if (args.length < 1) {
            System.err.println("Usage: java LeakSimulator <outputDir> [scaleFactor]");
            System.exit(1);
        }
        File outDir = new File(args[0]);
        if (!outDir.exists() && !outDir.mkdirs()) {
            throw new RuntimeException("Failed to create output directory: " + outDir);
        }
        int scale = args.length >= 2 ? Integer.parseInt(args[1]) : 1;
        long pid = ProcessHandle.current().pid();
        System.out.println("[LeakSimulator] PID=" + pid + " OutDir=" + outDir.getAbsolutePath() + " Scale=" + scale);

        // Setup simulated JBoss EAP 8.1.9 ModuleClassLoaders (2 instances for same deployment.order-app.war!)
        org.jboss.modules.Module warMod1 = new org.jboss.modules.Module("deployment.order-app.war");
        org.jboss.modules.Module warMod2 = new org.jboss.modules.Module("deployment.order-app.war");
        org.jboss.modules.ModuleClassLoader warCl1 = new org.jboss.modules.ModuleClassLoader(LeakSimulator.class.getClassLoader(), warMod1);
        org.jboss.modules.ModuleClassLoader warCl2 = new org.jboss.modules.ModuleClassLoader(LeakSimulator.class.getClassLoader(), warMod2);
        leakedLoaders.add(warCl1);
        leakedLoaders.add(warCl2);

        // Load real WAR classes through warCl1 (child-first) so CLASS_DUMP.classLoaderObjId == warCl1!
        Class<?> warDtoClass = warCl1.defineWarClass("com.example.orderapp.WarOrderDto", readClassBytes("com/example/orderapp/WarOrderDto.class"));
        Class<?> warCacheClass = warCl1.defineWarClass("com.example.orderapp.WarOrderCache", readClassBytes("com/example/orderapp/WarOrderCache.class"));
        // Also define a class on duplicate warCl2 so warCl2 appears as a duplicate WAR ClassLoader!
        warCl2.defineWarClass("com.example.orderapp.WarOrderDto", readClassBytes("com/example/orderapp/WarOrderDto.class"));

        // Baseline: small seed entries in WAR cache + normal baseline
        java.lang.reflect.Method addWarItem = warCacheClass.getMethod("addItems", int.class, int.class);
        addWarItem.invoke(null, 50 * scale, 4096);
        for (int i = 0; i < 40 * scale; i++) {
            OrderReportCache.REPORT_CACHE.put("base-" + i, new OrderReportDto("base-" + i, 4096));
        }

        // Start 2 simulated Undertow Worker Threads ("default task-1", "default task-2")
        CountDownLatch workersReady = new CountDownLatch(2);
        for (int t = 1; t <= 2; t++) {
            final int tid = t;
            Thread th = new Thread(() -> {
                // Deliberately forget AuditContextHolder.CURRENT.remove()!
                AuditContextHolder.CURRENT.set(new RequestAuditContext("undertow-req-" + tid, 512 * 1024 * scale));
                workersReady.countDown();
                try {
                    stopWorkers.await();
                } catch (InterruptedException ignored) {}
            }, "default task-" + t);
            th.setDaemon(true);
            th.start();
            workerThreads.add(th);
        }
        workersReady.await();

        // === PHASE 1: BEFORE (Baseline) ===
        System.gc();
        Thread.sleep(200);
        capture(pid, outDir, "01_before");

        // === PHASE 2: DURING (Peak load: BOTH real leaks AND transient load spike!) ===
        // Real WAR leak grows massively (1,500 items * 8KB ~= 12MB * scale)
        addWarItem.invoke(null, 1200 * scale, 8192);
        for (int i = 0; i < 800 * scale; i++) {
            OrderReportCache.REPORT_CACHE.put("during-" + i, new OrderReportDto("during-" + i, 8192));
        }
        // Undertow HTTP Sessions simulated
        for (int i = 0; i < 600 * scale; i++) {
            io.undertow.server.session.InMemorySessionManager.addSession("JSESS-" + i, 4096);
        }
        // DirectByteBuffers (40MB off-heap)
        for (int i = 0; i < 40; i++) {
            directBuffers.add(ByteBuffer.allocateDirect(1024 * 1024));
        }
        // Transient load spike (15MB * scale) that SHOULD be GC'd after test!
        for (int i = 0; i < 1500 * scale; i++) {
            transientDuringLoad.add(new TemporaryOrderBatch(10240));
        }
        capture(pid, outDir, "02_during");

        // === PHASE 3: AFTER (Load stopped, transient cleared + Full GC, leaks remain + slight soak growth!) ===
        transientDuringLoad.clear();
        transientDuringLoad = null;
        // Slight additional leak during cooldown
        addWarItem.invoke(null, 200 * scale, 8192);
        for (int i = 0; i < 150 * scale; i++) {
            OrderReportCache.REPORT_CACHE.put("after-" + i, new OrderReportDto("after-" + i, 8192));
        }
        System.gc();
        Thread.sleep(300);
        System.gc();
        Thread.sleep(200);
        capture(pid, outDir, "03_after");

        stopWorkers.countDown();
        System.out.println("[LeakSimulator] Successfully generated Before/During/After HPROF & Histogram dumps!");
    }

    private static byte[] readClassBytes(String resourcePath) throws Exception {
        try (InputStream is = LeakSimulator.class.getClassLoader().getResourceAsStream(resourcePath)) {
            if (is == null) throw new RuntimeException("Class resource not found: " + resourcePath);
            return is.readAllBytes();
        }
    }

    private static void capture(long pid, File outDir, String prefix) throws Exception {
        File histoFile = new File(outDir, prefix + "_histogram.txt");
        File hprofFile = new File(outDir, prefix + ".hprof");
        if (hprofFile.exists()) hprofFile.delete();

        System.out.println("[LeakSimulator] Capturing " + prefix + " histogram & hprof...");
        Process p1 = new ProcessBuilder("jcmd", String.valueOf(pid), "GC.class_histogram")
            .redirectErrorStream(true).start();
        byte[] histoOut = p1.getInputStream().readAllBytes();
        int rc1 = p1.waitFor();
        if (rc1 != 0) throw new RuntimeException("jcmd GC.class_histogram failed: " + new String(histoOut, StandardCharsets.UTF_8));
        try (FileOutputStream fos = new FileOutputStream(histoFile)) {
            fos.write(histoOut);
        }

        Process p2 = new ProcessBuilder("jcmd", String.valueOf(pid), "GC.heap_dump", hprofFile.getAbsolutePath())
            .redirectErrorStream(true).start();
        byte[] dumpOut = p2.getInputStream().readAllBytes();
        int rc2 = p2.waitFor();
        if (rc2 != 0) throw new RuntimeException("jcmd GC.heap_dump failed: " + new String(dumpOut, StandardCharsets.UTF_8));
        System.out.println("  -> " + histoFile.getName() + " (" + histoFile.length() + " B), " +
            hprofFile.getName() + " (" + (hprofFile.length() / 1024) + " KB)");
    }
}
