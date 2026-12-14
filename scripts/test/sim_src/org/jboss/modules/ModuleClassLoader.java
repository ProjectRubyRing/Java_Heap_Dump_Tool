package org.jboss.modules;

import java.util.HashMap;
import java.util.Map;

/**
 * JBoss EAP 8.1.9 の org.jboss.modules.ModuleClassLoader をテスト用に模擬するクラス。
 * 実環境と同一のフィールド名 `module` を持ち、WAR クラスを child-first でロードします。
 */
public class ModuleClassLoader extends ClassLoader {
    private final Module module;
    private final Map<String, Class<?>> defined = new HashMap<>();

    public ModuleClassLoader(ClassLoader parent, Module module) {
        super(parent);
        this.module = module;
    }

    public Module getModule() {
        return module;
    }

    public Class<?> defineWarClass(String className, byte[] bytecode) {
        Class<?> cls = defineClass(className, bytecode, 0, bytecode.length);
        defined.put(className, cls);
        return cls;
    }

    @Override
    protected Class<?> loadClass(String name, boolean resolve) throws ClassNotFoundException {
        synchronized (getClassLoadingLock(name)) {
            Class<?> c = defined.get(name);
            if (c != null) {
                if (resolve) resolveClass(c);
                return c;
            }
            return super.loadClass(name, resolve);
        }
    }
}
