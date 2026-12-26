# Add project specific ProGuard rules here.
# By default, the flags in this file are appended to flags specified
# in /usr/local/Cellar/android-sdk/24.3.3/tools/proguard/proguard-android.txt
# You can edit the include path and order by changing the proguardFiles
# directive in build.gradle.
#
# For more details, see
#   http://developer.android.com/guide/developing/tools/proguard.html

# Add any project specific keep options here:

# React Native's edge-to-edge setup uses window settings that Android 15 deprecated, and Google Play
# warns about them. MainActivity and values*/styles.xml do the same job, so leave React Native's out.
# This also covers React Native's <Modal>, which the app doesn't use.
-assumenosideeffects class com.facebook.react.views.view.WindowUtilKt {
    void enableEdgeToEdge(android.view.Window);
}
# Always on (edgeToEdgeEnabled in gradle.properties), so the older path can go as well.
-assumevalues class com.facebook.react.views.view.WindowUtilKt {
    boolean isEdgeToEdgeFeatureFlagOn return true;
    boolean isEdgeToEdgeFeatureFlagOn() return true;
}

# PDFBox (via react-native-html-to-pdf) can read JPEG 2000 images through an optional library that isn't
# bundled. PDFBox checks for it at runtime, and creating PDFs from HTML doesn't need it.
-dontwarn com.gemalto.jp2.JP2Decoder
