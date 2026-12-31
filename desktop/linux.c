#include <webkit2/webkit2.h>

static gboolean destination(WebKitDownload *download, const char *name, GtkWindow *parent) {
    GtkWidget *dialog = gtk_file_chooser_dialog_new("Save workbook", parent,
        GTK_FILE_CHOOSER_ACTION_SAVE, "_Cancel", GTK_RESPONSE_CANCEL,
        "_Save", GTK_RESPONSE_ACCEPT, NULL);
    GtkFileChooser *chooser = GTK_FILE_CHOOSER(dialog);
    gtk_file_chooser_set_do_overwrite_confirmation(chooser, TRUE);
    gtk_file_chooser_set_current_name(chooser, name);
    if (gtk_dialog_run(GTK_DIALOG(dialog)) == GTK_RESPONSE_ACCEPT) {
        g_autofree char *uri = gtk_file_chooser_get_uri(chooser);
        webkit_download_set_allow_overwrite(download, TRUE);
        webkit_download_set_destination(download, uri);
    } else {
        webkit_download_cancel(download);
    }
    gtk_widget_destroy(dialog);
    return TRUE;
}

static void downloading(WebKitWebContext *context, WebKitDownload *download, GtkWindow *parent) {
    g_signal_connect(download, "decide-destination", G_CALLBACK(destination), parent);
}

int main(int argc, char **argv) {
    gtk_init(&argc, &argv);
    g_set_application_name("Bloody Office Sheets");
    g_autofree char *exe = g_file_read_link("/proc/self/exe", NULL);
    g_autofree char *dir = g_path_get_dirname(exe);
    g_autofree char *path = g_build_filename(dir, "Sheets.html", NULL);
    if (!g_file_test(path, G_FILE_TEST_IS_REGULAR)) {
        g_printerr("Missing %s\n", path);
        return 1;
    }
    g_autofree char *uri = g_filename_to_uri(path, NULL, NULL);
    GtkWidget *window = gtk_window_new(GTK_WINDOW_TOPLEVEL);
    gtk_window_set_title(GTK_WINDOW(window), "Bloody Office Sheets");
    gtk_window_set_default_size(GTK_WINDOW(window), 1180, 760);
    g_signal_connect(window, "destroy", G_CALLBACK(gtk_main_quit), NULL);
    WebKitWebView *web = WEBKIT_WEB_VIEW(webkit_web_view_new());
    g_signal_connect(webkit_web_view_get_context(web), "download-started",
        G_CALLBACK(downloading), window);
    gtk_container_add(GTK_CONTAINER(window), GTK_WIDGET(web));
    webkit_web_view_load_uri(web, uri);
    gtk_widget_show_all(window);
    gtk_main();
    return 0;
}
