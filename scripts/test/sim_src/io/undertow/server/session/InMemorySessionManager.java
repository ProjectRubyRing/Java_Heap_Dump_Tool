package io.undertow.server.session;

import java.util.HashMap;
import java.util.Map;
import java.util.concurrent.ConcurrentHashMap;

/**
 * JBoss EAP 8.1.9 (Undertow) の InMemorySessionManager$SessionImpl をテスト用に模擬するクラス。
 */
public class InMemorySessionManager {
    public static final ConcurrentHashMap<String, SessionImpl> SESSIONS = new ConcurrentHashMap<>();

    public static class SessionImpl {
        public final String sessionId;
        public final Map<String, Object> attributes = new HashMap<>();

        public SessionImpl(String sessionId, int attrBytes) {
            this.sessionId = sessionId;
            this.attributes.put("cartPayload", new byte[attrBytes]);
            this.attributes.put("userName", "user-" + sessionId);
        }
    }

    public static void addSession(String id, int attrBytes) {
        SESSIONS.put(id, new SessionImpl(id, attrBytes));
    }
}
