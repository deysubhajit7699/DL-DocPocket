import java.util.Properties

plugins { id("com.android.application") }

// Release signing key (created locally, never committed). See keystore.properties.
val ks = Properties().apply { rootProject.file("keystore.properties").takeIf { it.exists() }?.inputStream()?.use { load(it) } }

android {
    namespace = "com.docpocket.app"
    compileSdk = 36

    defaultConfig {
        applicationId = "com.docpocket.app"
        minSdk = 26
        targetSdk = 36
        versionCode = 1
        versionName = "1.0"
    }

    signingConfigs {
        if (!ks.isEmpty) create("release") {
            storeFile = rootProject.file(ks.getProperty("storeFile"))
            storePassword = ks.getProperty("storePassword")
            keyAlias = ks.getProperty("keyAlias")
            keyPassword = ks.getProperty("keyPassword")
        }
    }

    buildTypes {
        release {
            isMinifyEnabled = true
            isShrinkResources = true
            proguardFiles(getDefaultProguardFile("proguard-android-optimize.txt"), "proguard-rules.pro")
            if (!ks.isEmpty) signingConfig = signingConfigs.getByName("release")
        }
    }

    // The whole document engine (HTML/JS) lives in ../../web and is bundled as app assets.
    sourceSets { getByName("main") { assets.srcDirs("../../web") } }

    compileOptions {
        sourceCompatibility = JavaVersion.VERSION_17
        targetCompatibility = JavaVersion.VERSION_17
    }
}
