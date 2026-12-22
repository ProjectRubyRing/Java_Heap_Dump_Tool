import com.sun.management.HotSpotDiagnosticMXBean;
import java.io.File;
import java.lang.management.ManagementFactory;
import java.util.*;
import java.util.concurrent.*;

/**
 * Keeps the same items in one collection of each kind and writes a heap dump before and after a change.
 * Before: ITEM-0 to ITEM-9. After: ITEM-5 to ITEM-204, and ITEM-7 has another status.
 * Used by SuspectFigures.Tests.ps1 with JDK 8 and later, whose collections store their items differently.
 */
public class HeldCollections {
    static final class Item implements Comparable<Item> {
        final String id;
        String status = "NEW";

        Item(String id) { this.id = id; }

        @Override public int compareTo(Item other) { return id.compareTo(other.id); }
    }

    static final class Cache {
        final int maxSize = 1000;
        final Map<String, Item> store = new HashMap<>();
    }

    static final class Service {
        final Cache cache = new Cache();
    }

    static final class Context {
        final List<Item> items = new ArrayList<>();
    }

    static final Map<String, Item> HASH_MAP = new HashMap<>();
    static final Map<String, Item> LINKED_HASH_MAP = new LinkedHashMap<>();
    static final Map<String, Item> WEAK_HASH_MAP = new WeakHashMap<>();
    static final Map<String, Item> IDENTITY_MAP = new IdentityHashMap<>();
    static final Map<String, Item> HASHTABLE = new Hashtable<>();
    static final Map<String, Item> TREE_MAP = new TreeMap<>();
    static final Map<String, Item> CONCURRENT_MAP = new ConcurrentHashMap<>();
    static final Map<String, Item> SKIP_LIST_MAP = new ConcurrentSkipListMap<>();
    static final Map<String, Item> SYNCHRONIZED_MAP = Collections.synchronizedMap(new HashMap<String, Item>());
    static final Service SERVICE = new Service();

    static final Collection<Item> ARRAY_LIST = new ArrayList<>();
    static final Collection<Item> LINKED_LIST = new LinkedList<>();
    static final Collection<Item> VECTOR = new Vector<>();
    static final Collection<Item> COPY_ON_WRITE_LIST = new CopyOnWriteArrayList<>();
    static final Collection<Item> SYNCHRONIZED_LIST = Collections.synchronizedList(new ArrayList<Item>());
    static final Collection<Item> HASH_SET = new HashSet<>();
    static final Collection<Item> TREE_SET = new TreeSet<>();
    static final Collection<Item> SKIP_LIST_SET = new ConcurrentSkipListSet<>();
    static final Collection<Item> CONCURRENT_SET = ConcurrentHashMap.newKeySet();
    static final Collection<Item> ARRAY_DEQUE = new ArrayDeque<>();
    static final Collection<Item> PRIORITY_QUEUE = new PriorityQueue<>();
    static final Collection<Item> LINKED_QUEUE = new ConcurrentLinkedQueue<>();
    static final Collection<Item> LINKED_DEQUE = new ConcurrentLinkedDeque<>();
    static final Collection<Item> ARRAY_BLOCKING_QUEUE = new ArrayBlockingQueue<>(300);
    static final Collection<Item> LINKED_BLOCKING_QUEUE = new LinkedBlockingQueue<>();
    static final Collection<Item> LINKED_BLOCKING_DEQUE = new LinkedBlockingDeque<>();
    static final ThreadLocal<Context> CONTEXT = new ThreadLocal<>();

    // Replaced as a whole.
    static Map<?, ?> immutableMap;
    static Collection<?> immutableList;
    static Collection<?> immutableSet;
    static List<Item> asList;
    static Item[] array;

    private static List<Map<String, Item>> maps() {
        return Arrays.asList(HASH_MAP, LINKED_HASH_MAP, WEAK_HASH_MAP, IDENTITY_MAP, HASHTABLE, TREE_MAP, CONCURRENT_MAP, SKIP_LIST_MAP,
            SYNCHRONIZED_MAP, SERVICE.cache.store);
    }

    private static List<Collection<Item>> collections() {
        return Arrays.asList(ARRAY_LIST, LINKED_LIST, VECTOR, COPY_ON_WRITE_LIST, SYNCHRONIZED_LIST, HASH_SET, TREE_SET, SKIP_LIST_SET,
            CONCURRENT_SET, ARRAY_DEQUE, PRIORITY_QUEUE, LINKED_QUEUE, LINKED_DEQUE, ARRAY_BLOCKING_QUEUE, LINKED_BLOCKING_QUEUE,
            LINKED_BLOCKING_DEQUE, CONTEXT.get().items);
    }

    private static void add(int from, int to) {
        for (int i = from; i < to; i++) {
            Item item = new Item("ITEM-" + i);
            for (Map<String, Item> map : maps()) map.put(item.id, item);
            for (Collection<Item> collection : collections()) collection.add(item);
        }
    }

    // List.copyOf and the like exist since JDK 10. Older versions keep the wrapper that is passed in.
    private static Object copyOf(Class<?> type, Class<?> parameter, Object wrapper) {
        try {
            return type.getMethod("copyOf", parameter).invoke(null, wrapper);
        } catch (ReflectiveOperationException e) {
            return wrapper;
        }
    }

    private static void dump(String directory, String name) throws Exception {
        immutableMap = (Map<?, ?>) copyOf(Map.class, Map.class, Collections.unmodifiableMap(new HashMap<>(HASH_MAP)));
        immutableList = (Collection<?>) copyOf(List.class, Collection.class, Collections.unmodifiableList(new ArrayList<>(ARRAY_LIST)));
        immutableSet = (Collection<?>) copyOf(Set.class, Collection.class, Collections.unmodifiableSet(new HashSet<>(ARRAY_LIST)));
        array = ARRAY_LIST.toArray(new Item[0]);
        asList = Arrays.asList(array.clone());
        ManagementFactory.getPlatformMXBean(HotSpotDiagnosticMXBean.class).dumpHeap(new File(directory, name).getPath(), true);
    }

    public static void main(String[] args) throws Exception {
        CONTEXT.set(new Context());
        add(0, 10);
        dump(args[0], "Before.hprof");
        add(10, 205);
        for (int i = 0; i < 5; i++) {
            final String gone = "ITEM-" + i;
            for (Map<String, Item> map : maps()) map.keySet().removeIf(key -> key.equals(gone));
            for (Collection<Item> collection : collections()) collection.removeIf(item -> item.id.equals(gone));
        }
        HASH_MAP.get("ITEM-7").status = "SHIPPED";
        dump(args[0], "After.hprof");
    }
}
