package com.trio.foldersynclite

import android.content.Intent
import android.net.Uri
import android.os.Bundle
import android.widget.Button
import android.widget.EditText
import android.widget.RadioGroup
import android.widget.TextView
import androidx.appcompat.app.AppCompatActivity
import androidx.documentfile.provider.DocumentFile
import com.microsoft.identity.client.*
import com.microsoft.identity.client.exception.MsalException
import okhttp3.*
import org.json.JSONObject
import org.json.JSONArray
import java.io.IOException
import java.util.Base64
import java.util.concurrent.TimeUnit

/** Where a destination resolves to. */
data class Destination(val driveId: String, val folderId: String, val label: String)

/**
 * Folder Sync Lite
 *
 * Deliberately asks for ONLY these two delegated Microsoft Graph scopes:
 *   - User.Read       (basic sign-in)
 *   - Files.ReadWrite (the signed-in user's own files + anything explicitly
 *                      shared with them — NOT every file in the company)
 *
 * It never requests Sites.Read.All / Sites.ReadWrite.All / Files.ReadWrite.All.
 * Those are the scopes that trigger "Need admin approval". By staying inside
 * Files.ReadWrite and resolving the shared folder through the Graph "shares"
 * API (see GraphClient.resolveShareLink), this app only ever touches a
 * folder the user was specifically given a share link to — which is exactly
 * what Files.ReadWrite already covers.
 *
 * IMPORTANT CAVEAT (read the README): if your organization's admin has set
 * "User consent = Do not allow" tenant-wide, EVERY app — including this one
 * — will still hit the admin-approval screen on first sign-in, regardless of
 * scope. That is a tenant policy switch, not something any app can route
 * around. This app is built to work the moment that policy allows
 * low-impact self-consent (the Microsoft default), or the moment an admin
 * grants it once.
 */
class MainActivity : AppCompatActivity() {

    private lateinit var msalApp: ISingleAccountPublicClientApplication
    private val scopes = arrayOf("User.Read", "Files.ReadWrite")

    private var accessToken: String? = null
    private var pickedFolderUri: Uri? = null

    private val http = OkHttpClient.Builder()
        .connectTimeout(30, TimeUnit.SECONDS)
        .readTimeout(60, TimeUnit.SECONDS)
        .build()

    private lateinit var tvLog: TextView
    private lateinit var tvAccount: TextView
    private lateinit var tvFolder: TextView
    private lateinit var etShareLink: EditText
    private lateinit var etOneDrivePath: EditText
    private lateinit var rgDestType: RadioGroup

    private val pickFolderLauncher =
        registerForActivityResult(androidx.activity.result.contract.ActivityResultContracts.OpenDocumentTree()) { uri ->
            if (uri != null) {
                contentResolver.takePersistableUriPermission(
                    uri,
                    Intent.FLAG_GRANT_READ_URI_PERMISSION
                )
                pickedFolderUri = uri
                tvFolder.text = "Folder: ${uri.lastPathSegment}"
                log("Local folder selected.")
            }
        }

    override fun onCreate(savedInstanceState: Bundle?) {
        super.onCreate(savedInstanceState)
        setContentView(R.layout.activity_main)

        tvLog = findViewById(R.id.tvLog)
        tvAccount = findViewById(R.id.tvAccount)
        tvFolder = findViewById(R.id.tvFolder)
        etShareLink = findViewById(R.id.etShareLink)
        etOneDrivePath = findViewById(R.id.etOneDrivePath)
        rgDestType = findViewById(R.id.rgDestType)

        rgDestType.setOnCheckedChangeListener { _, checkedId ->
            val isSharePoint = checkedId == R.id.rbSharePoint
            etShareLink.visibility = if (isSharePoint) android.view.View.VISIBLE else android.view.View.GONE
            etOneDrivePath.visibility = if (isSharePoint) android.view.View.GONE else android.view.View.VISIBLE
        }

        PublicClientApplication.createSingleAccountPublicClientApplication(
            this,
            R.raw.auth_config,
            object : IPublicClientApplication.ISingleAccountApplicationCreatedListener {
                override fun onCreated(application: ISingleAccountPublicClientApplication) {
                    msalApp = application
                    log("MSAL ready.")
                    trySilentSignIn()
                }

                override fun onError(exception: MsalException) {
                    log("MSAL init failed: ${exception.message}")
                }
            }
        )

        findViewById<Button>(R.id.btnSignIn).setOnClickListener { signIn() }
        findViewById<Button>(R.id.btnPickFolder).setOnClickListener {
            pickFolderLauncher.launch(null)
        }
        findViewById<Button>(R.id.btnSync).setOnClickListener { sync() }
        findViewById<Button>(R.id.btnFindDupes).setOnClickListener { findDuplicatesInDestination() }
    }

    /** Tries to reuse the last signed-in account without showing the browser,
     *  so sign-in only happens once, not on every app open. */
    private fun trySilentSignIn() {
        msalApp.getCurrentAccountAsync(object : ISingleAccountPublicClientApplication.CurrentAccountCallback {
            override fun onAccountLoaded(activeAccount: IAccount?) {
                if (activeAccount == null) return
                val params = AcquireTokenSilentParameters.Builder()
                    .withScopes(scopes.toList())
                    .forAccount(activeAccount)
                    .fromAuthority(activeAccount.authority)
                    .build()
                msalApp.acquireTokenSilentAsync(params, object : SilentAuthenticationCallback {
                    override fun onSuccess(result: IAuthenticationResult) {
                        accessToken = result.accessToken
                        tvAccount.text = "Signed in as: ${activeAccount.username} (silent)"
                        log("Silent sign-in OK, no login screen needed.")
                    }

                    override fun onError(exception: MsalException) {
                        log("Silent sign-in failed (${exception.message}); use the Sign in button.")
                    }
                })
            }

            override fun onAccountChanged(priorAccount: IAccount?, currentAccount: IAccount?) {}
            override fun onError(exception: MsalException) {
                log("Could not check for existing account: ${exception.message}")
            }
        })
    }

    private fun signIn() {
        if (!::msalApp.isInitialized) {
            log("MSAL not ready yet, try again in a second.")
            return
        }
        val params = AcquireTokenParameters.Builder()
            .startAuthorizationFromActivity(this)
            .withScopes(scopes.toList())
            .withCallback(object : AuthenticationCallback {
                override fun onSuccess(result: IAuthenticationResult) {
                    accessToken = result.accessToken
                    tvAccount.text = "Signed in as: ${result.account.username}"
                    log("Sign-in OK. Token acquired for scopes: ${scopes.joinToString()}")
                }

                override fun onError(exception: MsalException) {
                    log("Sign-in failed: ${exception.message}")
                    log("If this says 'need admin approval', your tenant has user consent disabled tenant-wide — see README.")
                }

                override fun onCancel() {
                    log("Sign-in cancelled.")
                }
            })
            .build()
        msalApp.acquireToken(params)
    }

    /** Resolves whichever destination (OneDrive path or SharePoint link) is
     *  currently selected, so Sync and Find-duplicates share one path. */
    private fun resolveSelectedDestination(
        token: String,
        onResolved: (Destination) -> Unit,
        onError: (String) -> Unit
    ) {
        val useSharePoint = rgDestType.checkedRadioButtonId == R.id.rbSharePoint
        if (useSharePoint) {
            val link = etShareLink.text.toString().trim()
            if (link.isEmpty()) { onError("Paste a SharePoint share link first."); return }
            GraphClient.resolveShareLink(http, token, link,
                onSuccess = { driveId, itemId, name -> onResolved(Destination(driveId, itemId, "SharePoint: $name")) },
                onError = onError
            )
        } else {
            val path = etOneDrivePath.text.toString().trim().trim('/')
            if (path.isEmpty()) { onError("Enter a OneDrive folder path first, e.g. Documents/PhotosSync."); return }
            GraphClient.resolveOneDrivePath(http, token, path,
                onSuccess = { driveId, itemId -> onResolved(Destination(driveId, itemId, "OneDrive: /$path")) },
                onError = { msg -> onError("$msg (does the folder exist yet?)") }
            )
        }
    }

    private fun sync() {
        val folder = pickedFolderUri
        val token = accessToken
        if (token == null) { log("Sign in first."); return }
        if (folder == null) { log("Pick a local source folder first."); return }

        log("Resolving destination...")
        resolveSelectedDestination(token,
            onResolved = { dest -> checkDuplicatesThenUpload(token, dest, folder) },
            onError = { msg -> log("Could not resolve destination: $msg") }
        )
    }

    /** Scans the destination folder on its own, any time — not tied to an
     *  upload — and reports files inside it that duplicate each other
     *  (e.g. leftover "photo(1).jpg" copies from earlier syncs). */
    private fun findDuplicatesInDestination() {
        val token = accessToken
        if (token == null) { log("Sign in first."); return }

        log("Resolving destination for duplicate scan...")
        resolveSelectedDestination(token,
            onResolved = { dest ->
                log("Scanning ${dest.label} for duplicates...")
                GraphClient.listChildrenDetailed(http, token, dest.driveId, dest.folderId,
                    onSuccess = { items ->
                        // Group first by content hash when available (exact match,
                        // catches renamed copies too); fall back to name+size.
                        val byHash = items.filter { it.hash != null }.groupBy { it.hash }
                        val byNameSize = items.filter { it.hash == null }.groupBy { it.name to it.size }

                        val dupGroups = mutableListOf<List<GraphClient.Item>>()
                        byHash.values.filter { it.size > 1 }.forEach { dupGroups.add(it) }
                        byNameSize.values.filter { it.size > 1 }.forEach { dupGroups.add(it) }

                        if (dupGroups.isEmpty()) {
                            log("No duplicates found in ${dest.label} (${items.size} file(s) checked).")
                        } else {
                            log("Found ${dupGroups.size} duplicate set(s) in ${dest.label}:")
                            dupGroups.forEach { group ->
                                val names = group.joinToString(", ") { "${it.name} (${it.size}B)" }
                                log("  • duplicate set: $names")
                            }
                        }
                    },
                    onError = { msg -> log("Could not scan ${dest.label}: $msg") }
                )
            },
            onError = { msg -> log("Could not resolve destination: $msg") }
        )
    }

    /** Lists what's already in the destination folder, then only uploads
     *  local files whose name+size don't already match something there. */
    private fun checkDuplicatesThenUpload(token: String, dest: Destination, treeUri: Uri) {
        val dir = DocumentFile.fromTreeUri(this, treeUri) ?: run {
            log("Could not open picked source folder."); return
        }
        val localFiles = dir.listFiles().filter { it.isFile }
        if (localFiles.isEmpty()) {
            log("No files found in the source folder (subfolders aren't walked in this simple version)."); return
        }

        log("Checking ${dest.label} for existing files (duplicate check)...")
        GraphClient.listChildren(http, token, dest.driveId, dest.folderId,
            onSuccess = { existing ->
                val skip = mutableListOf<String>()
                val upload = mutableListOf<DocumentFile>()
                for (f in localFiles) {
                    val name = f.name ?: continue
                    val match = existing[name]
                    if (match != null && match == f.length()) {
                        skip.add(name)
                    } else {
                        upload.add(f)
                    }
                }
                if (skip.isNotEmpty()) log("Skipping ${skip.size} duplicate(s) already in ${dest.label}: ${skip.joinToString()}")
                if (upload.isEmpty()) { log("Nothing new to upload."); return@listChildren }

                log("Uploading ${upload.size} new file(s) to ${dest.label} ...")
                for (f in upload) {
                    val name = f.name ?: continue
                    try {
                        contentResolver.openInputStream(f.uri)?.use { input ->
                            val bytes = input.readBytes()
                            GraphClient.uploadFile(http, token, dest.driveId, dest.folderId, name, bytes,
                                onSuccess = { log("Uploaded: $name") },
                                onError = { msg -> log("Failed: $name -> $msg") }
                            )
                        }
                    } catch (e: IOException) {
                        log("Error reading $name: ${e.message}")
                    }
                }
            },
            onError = { msg -> log("Could not list ${dest.label} for duplicate check: $msg") }
        )
    }

    private fun log(msg: String) {
        runOnUiThread {
            tvLog.text = "${tvLog.text}\n$msg"
        }
    }
}

/**
 * Minimal direct-Graph client. Only two calls are needed for this app:
 *  1) Resolve a share link into a driveId + itemId (the "Access shared items" API).
 *  2) Upload a file into that folder.
 * Both work under the Files.ReadWrite scope because the user already has
 * explicit access to this one item via the share link.
 */
object GraphClient {

    private const val GRAPH = "https://graph.microsoft.com/v1.0"

    /** Encodes a sharing URL into the "u!" share token Graph expects. */
    private fun encodeShareUrl(url: String): String {
        val base64 = Base64.getUrlEncoder().encodeToString(url.toByteArray(Charsets.UTF_8))
            .trimEnd('=')
        return "u!$base64"
    }

    fun resolveShareLink(
        http: OkHttpClient,
        token: String,
        shareLink: String,
        onSuccess: (driveId: String, itemId: String, name: String) -> Unit,
        onError: (String) -> Unit
    ) {
        val shareId = encodeShareUrl(shareLink)
        val request = Request.Builder()
            .url("$GRAPH/shares/$shareId/driveItem?\$select=id,name,parentReference")
            .header("Authorization", "Bearer $token")
            .get()
            .build()

        http.newCall(request).enqueue(object : Callback {
            override fun onFailure(call: Call, e: IOException) {
                onError(e.message ?: "network error")
            }

            override fun onResponse(call: Call, response: Response) {
                response.use {
                    val body = it.body?.string().orEmpty()
                    if (!it.isSuccessful) {
                        onError("HTTP ${it.code}: $body")
                        return
                    }
                    try {
                        val json = JSONObject(body)
                        val itemId = json.getString("id")
                        val name = json.optString("name", "(folder)")
                        val driveId = json.getJSONObject("parentReference").getString("driveId")
                        onSuccess(driveId, itemId, name)
                    } catch (e: Exception) {
                        onError("Unexpected response: ${e.message}")
                    }
                }
            }
        })
    }

    /** Resolves a path inside the signed-in user's own OneDrive, e.g.
     *  "Documents/PhotosSync", into a driveId + itemId. Uses /me/drive,
     *  which is covered by Files.ReadWrite (the user's own drive). */
    fun resolveOneDrivePath(
        http: OkHttpClient,
        token: String,
        path: String,
        onSuccess: (driveId: String, itemId: String) -> Unit,
        onError: (String) -> Unit
    ) {
        val encodedPath = path.split("/").joinToString("/") { Uri.encode(it) }
        val request = Request.Builder()
            .url("$GRAPH/me/drive/root:/$encodedPath?\$select=id,parentReference")
            .header("Authorization", "Bearer $token")
            .get()
            .build()

        http.newCall(request).enqueue(object : Callback {
            override fun onFailure(call: Call, e: IOException) {
                onError(e.message ?: "network error")
            }

            override fun onResponse(call: Call, response: Response) {
                response.use {
                    val body = it.body?.string().orEmpty()
                    if (!it.isSuccessful) {
                        onError("HTTP ${it.code}: $body")
                        return
                    }
                    try {
                        val json = JSONObject(body)
                        val itemId = json.getString("id")
                        val driveId = json.getJSONObject("parentReference").getString("driveId")
                        onSuccess(driveId, itemId)
                    } catch (e: Exception) {
                        onError("Unexpected response: ${e.message}")
                    }
                }
            }
        })
    }

    /** Lists a folder's immediate children as a name -> size map, used to
     *  detect duplicates before uploading. Only one page (top 999) is
     *  fetched, which is enough for normal sync folders. */
    fun listChildren(
        http: OkHttpClient,
        token: String,
        driveId: String,
        folderId: String,
        onSuccess: (Map<String, Long>) -> Unit,
        onError: (String) -> Unit
    ) {
        val request = Request.Builder()
            .url("$GRAPH/drives/$driveId/items/$folderId/children?\$select=name,size&\$top=999")
            .header("Authorization", "Bearer $token")
            .get()
            .build()

        http.newCall(request).enqueue(object : Callback {
            override fun onFailure(call: Call, e: IOException) {
                onError(e.message ?: "network error")
            }

            override fun onResponse(call: Call, response: Response) {
                response.use {
                    val body = it.body?.string().orEmpty()
                    if (!it.isSuccessful) {
                        onError("HTTP ${it.code}: $body")
                        return
                    }
                    try {
                        val arr: JSONArray = JSONObject(body).getJSONArray("value")
                        val map = mutableMapOf<String, Long>()
                        for (i in 0 until arr.length()) {
                            val item = arr.getJSONObject(i)
                            map[item.getString("name")] = item.optLong("size", -1)
                        }
                        onSuccess(map)
                    } catch (e: Exception) {
                        onError("Unexpected response: ${e.message}")
                    }
                }
            }
        })
    }

    data class Item(val name: String, val size: Long, val hash: String?)

    /** Like listChildren, but also pulls each file's quickXorHash (OneDrive's
     *  content hash) so the duplicate scanner can catch renamed copies too,
     *  not just same-name same-size ones. Falls back to null hash if the
     *  file type doesn't have one (Graph omits it for some file kinds). */
    fun listChildrenDetailed(
        http: OkHttpClient,
        token: String,
        driveId: String,
        folderId: String,
        onSuccess: (List<Item>) -> Unit,
        onError: (String) -> Unit
    ) {
        val request = Request.Builder()
            .url("$GRAPH/drives/$driveId/items/$folderId/children?\$select=name,size,file&\$top=999")
            .header("Authorization", "Bearer $token")
            .get()
            .build()

        http.newCall(request).enqueue(object : Callback {
            override fun onFailure(call: Call, e: IOException) {
                onError(e.message ?: "network error")
            }

            override fun onResponse(call: Call, response: Response) {
                response.use {
                    val body = it.body?.string().orEmpty()
                    if (!it.isSuccessful) {
                        onError("HTTP ${it.code}: $body")
                        return
                    }
                    try {
                        val arr: JSONArray = JSONObject(body).getJSONArray("value")
                        val list = mutableListOf<Item>()
                        for (i in 0 until arr.length()) {
                            val obj = arr.getJSONObject(i)
                            val name = obj.getString("name")
                            val size = obj.optLong("size", -1)
                            val hash = obj.optJSONObject("file")
                                ?.optJSONObject("hashes")
                                ?.optString("quickXorHash", null)
                            list.add(Item(name, size, hash))
                        }
                        onSuccess(list)
                    } catch (e: Exception) {
                        onError("Unexpected response: ${e.message}")
                    }
                }
            }
        })
    }

    /**
     * Simple upload — fine for files under ~4 MB. For larger files (big
     * photos/videos), Graph requires an upload session instead; see README
     * for the createUploadSession variant if you need that.
     */
    fun uploadFile(
        http: OkHttpClient,
        token: String,
        driveId: String,
        folderId: String,
        fileName: String,
        bytes: ByteArray,
        onSuccess: () -> Unit,
        onError: (String) -> Unit
    ) {
        val encodedName = Uri.encode(fileName)
        val url = "$GRAPH/drives/$driveId/items/$folderId:/$encodedName:/content"
        val body = bytes.toRequestBody()
        val request = Request.Builder()
            .url(url)
            .header("Authorization", "Bearer $token")
            .put(body)
            .build()

        http.newCall(request).enqueue(object : Callback {
            override fun onFailure(call: Call, e: IOException) {
                onError(e.message ?: "network error")
            }

            override fun onResponse(call: Call, response: Response) {
                response.use {
                    if (it.isSuccessful) onSuccess()
                    else onError("HTTP ${it.code}: ${it.body?.string()}")
                }
            }
        })
    }
}

private fun ByteArray.toRequestBody(): RequestBody =
    RequestBody.create(MediaType.parse("application/octet-stream"), this)
