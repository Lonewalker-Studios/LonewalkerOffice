package com.lonewalkerstudios.lonewalkeroffice

import android.content.Intent
import android.content.res.Configuration
import android.net.Uri
import android.os.Bundle
import android.provider.OpenableColumns
import androidx.core.content.IntentCompat
import androidx.core.view.WindowCompat
import com.facebook.react.ReactActivity
import com.facebook.react.ReactActivityDelegate
import com.facebook.react.defaults.DefaultReactActivityDelegate

class MainActivity : ReactActivity() {

  /**
   * Returns the name of the main component registered from JavaScript. This is used to schedule
   * rendering of the component.
   */
  override fun getMainComponentName(): String = "LonewalkerOffice"

  /**
   * Returns the instance of the [ReactActivityDelegate].
   */
  override fun createReactActivityDelegate(): ReactActivityDelegate =
      object : DefaultReactActivityDelegate(this, mainComponentName) {
        // versionName from app/build.gradle, for the home screen.
        override fun getLaunchOptions() =
            Bundle().apply {
              putString("version", BuildConfig.VERSION_NAME)
            }
      }

  override fun onCreate(savedInstanceState: Bundle?) {
    // After a restore the intent is an old one the user has already dealt with.
    if (savedInstanceState == null) addFileName(intent) else intent.data = null
    super.onCreate(savedInstanceState)
    // Draw behind the system bars; styles.xml makes them see-through.
    WindowCompat.setDecorFitsSystemWindows(window, false)
    matchNavigationBar(resources.configuration)
  }

  override fun onConfigurationChanged(newConfig: Configuration) {
    super.onConfigurationChanged(newConfig)
    matchNavigationBar(newConfig)
  }

  /** Dark buttons on the light theme, light buttons on the dark one. */
  private fun matchNavigationBar(config: Configuration) {
    val night = config.uiMode and Configuration.UI_MODE_NIGHT_MASK == Configuration.UI_MODE_NIGHT_YES
    WindowCompat.getInsetsController(window, window.decorView).isAppearanceLightNavigationBars = !night
  }

  override fun onNewIntent(intent: Intent) {
    addFileName(intent)
    super.onNewIntent(intent)
  }

  /**
   * Content addresses don't say what the file is called, so pass its name along for App.tsx. Files
   * sent with "Share" or "Edit" are turned into "Open", the only kind React Native passes on.
   */
  private fun addFileName(intent: Intent) {
    val uri =
        when (intent.action) {
          Intent.ACTION_VIEW, Intent.ACTION_EDIT -> intent.data
          Intent.ACTION_SEND ->
              IntentCompat.getParcelableExtra(intent, Intent.EXTRA_STREAM, Uri::class.java)
          else -> null
        } ?: return
    if (uri.scheme != "content") return
    val name =
        try {
          contentResolver
              .query(uri, arrayOf(OpenableColumns.DISPLAY_NAME), null, null, null)
              ?.use { if (it.moveToFirst()) it.getString(0) else null }
        } catch (e: Exception) {
          null
        }
    intent.action = Intent.ACTION_VIEW
    intent.data =
        Uri.parse("$uri#name=" + Uri.encode(name ?: uri.lastPathSegment ?: "File"))
  }

  @Deprecated("Deprecated in Java")
  override fun onActivityResult(requestCode: Int, resultCode: Int, data: Intent?) {
    // Keep access to files made with "Save as", so Recent can open them after a restart.
    val uri = data?.data
    if (resultCode == RESULT_OK && uri?.scheme == "content") {
      try {
        contentResolver.takePersistableUriPermission(
            uri,
            Intent.FLAG_GRANT_READ_URI_PERMISSION or Intent.FLAG_GRANT_WRITE_URI_PERMISSION,
        )
      } catch (e: SecurityException) {
        // This storage app doesn't offer lasting access.
      }
    }
    super.onActivityResult(requestCode, resultCode, data)
  }
}
