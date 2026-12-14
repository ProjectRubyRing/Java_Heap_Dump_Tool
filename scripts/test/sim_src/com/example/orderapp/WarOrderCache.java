package com.example.orderapp;

import java.util.concurrent.ConcurrentHashMap;

/**
 * ModuleClassLoader ("deployment.order-app.war") によってロードされる WAR 内リーククラス。
 */
public class WarOrderCache {
    public static final ConcurrentHashMap<String, WarOrderDto> WAR_STATIC_MAP = new ConcurrentHashMap<>();
    private static int seq = 0;

    public static void addItems(int count, int payloadBytes) {
        for (int i = 0; i < count; i++) {
            int id = ++seq;
            WAR_STATIC_MAP.put("ORD-" + id, new WarOrderDto("ORD-" + id, payloadBytes));
        }
    }
}
