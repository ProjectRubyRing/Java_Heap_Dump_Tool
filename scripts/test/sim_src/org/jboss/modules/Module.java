package org.jboss.modules;

/**
 * JBoss EAP 8.1.9 の org.jboss.modules.Module / ModuleClassLoader をテスト用に模擬するクラス群。
 */
public class Module {
    private final String name;

    public Module(String name) {
        this.name = name;
    }

    public String getName() {
        return name;
    }
}
