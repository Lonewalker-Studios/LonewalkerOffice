package com.lonewalkerstudios.lonewalkeroffice

import android.content.Intent
import android.net.Uri
import android.os.Bundle
import android.provider.OpenableColumns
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
      DefaultReactActivityDelegate(this, mainComponentName)

  override fun onCreate(savedInstanceState: Bundle?) {
    // After a restore the intent is an old one the user has already dealt with.
    if (savedInstanceState == null) addFileName(intent) else intent.data = null
    super.onCreate(savedInstanceState)
  }

  override fun onNewIntent(intent: Intent) {
    addFileName(intent)
    super.onNewIntent(intent)
  }

  /** Content addresses don't say what the file is called, so pass its name along for App.tsx. */
  private fun addFileName(intent: Intent) {
    val uri = intent.data ?: return
    if (intent.action != Intent.ACTION_VIEW || uri.scheme != "content") return
    val name =
        try {
          contentResolver
              .query(uri, arrayOf(OpenableColumns.DISPLAY_NAME), null, null, null)
              ?.use { if (it.moveToFirst()) it.getString(0) else null }
        } catch (e: Exception) {
          null
        }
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
