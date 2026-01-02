package main

import (
	"bytes"
	"embed"
	"encoding/json"
	"fmt"
	"html/template"
	"io"
	"log"
	"net/http"
	"os"
	"path"
	"time"
)

//go:embed templates/*.html
var templateFs embed.FS

type FileServer struct {
	store     *Storage
	templates *template.Template
	logBuf    *bytes.Buffer // For request Logging.
}

type FileInfo struct {
	Name string
	Size int64
}

type PageData struct {
	Dir       string
	Files     []FileInfo
	Uploads   int64
	Downloads int64
}

type responseWriter struct {
	http.ResponseWriter
	status int
}

func NewFileServer(store *Storage) *FileServer {
	tmp1 := template.Must(template.New("files").ParseFS(templateFs, "templates/*html"))
	return &FileServer{
		store:     store,
		templates: tmp1,
		logBuf:    new(bytes.Buffer),
	}
}

// Logging Middleware with LimitedTeeReader
func (fs *FileServer) loggingMiddleware(next http.Handler) http.Handler {
	return http.HandlerFunc(func(w http.ResponseWriter, r *http.Request) {
		var bodyPreview string
		if r.Body != nil && r.ContentLength > 0 {
			tee := LimitedTeeReader(r.Body, fs.logBuf, 1024)
			r.Body = io.NopCloser(tee)
		}

		start := time.Now()
		rw := &responseWriter{ResponseWriter: w, status: http.StatusOK}
		next.ServeHTTP(rw, r)

		// Better log format
		duration := time.Since(start)
		if r.FormValue("file") != "" {
			// Upload path
			filename := r.FormValue("file")
			bodyPreview = fmt.Sprintf("upload filename=%q size=%d", filename, r.ContentLength)
		} else {
			bodyPreview = fs.logBuf.String()
			if len(bodyPreview) > 100 {
				bodyPreview = bodyPreview[:100] + "..."
			}
		}

		log.Printf("%s %s %d %v - %s",
			r.Method, r.URL.Path, rw.status, duration, bodyPreview)

		fs.logBuf.Reset()
	})
}

func (fs *FileServer) ListFiles(w http.ResponseWriter, r *http.Request) {
	files, err := fs.store.ListFiles()
	if err != nil {
		http.Error(w, "Internal Error", http.StatusInternalServerError)
		return
	}

	fileInfos := make([]FileInfo, len(files))
	for i, f := range files {
		info, _ := os.Stat(path.Join(fs.store.dir, f))
		fileInfos[i] = FileInfo{
			Name: f,
			Size: info.Size(),
		}
	}

	data := PageData{
		Dir:       fs.store.dir,
		Files:     fileInfos,
		Uploads:   func() int64 { uploads, _ := fs.store.Metrics(); return uploads }(),
		Downloads: func() int64 { _, downloads := fs.store.Metrics(); return downloads }(),
	}

	fs.templates.ExecuteTemplate(w, "files.html", data)
}

func (fs *FileServer) UploadFile(w http.ResponseWriter, r *http.Request) {
	if r.ContentLength > 10*1024*1024 { // 10MB client-side check
		http.Error(w, "File too large", http.StatusRequestEntityTooLarge)
		return
	}

	file, header, err := r.FormFile("file")
	if err != nil {
		http.Error(w, "Missing File", http.StatusBadRequest)
		return
	}

	defer file.Close()

	// Double Security: Server side limit
	data, err := ReadLimitedBody(file, 10*1024*1024)
	if err != nil {
		http.Error(w, err.Error(), http.StatusRequestEntityTooLarge)
		return
	}

	progress := func(read, total int64) {
		log.Printf("Uploading %s: %.0f%% (%d/%d)", header.Filename, float64(read)/float64(total)*100, read, total)
	}

	if err := fs.store.Upload(header.Filename, bytes.NewReader(data), int64(len(data)), progress); err != nil {
		http.Error(w, fmt.Sprintf("Upload failed: %v", err), http.StatusInternalServerError)
		return
	}

	http.Redirect(w, r, "/", http.StatusSeeOther)
}

func (fs *FileServer) DownloadFiles(w http.ResponseWriter, r *http.Request) {
	filename := path.Base(r.URL.Path)
	if filename == "" || filename == "." || filename == "/" {
		http.NotFound(w, r)
		return
	}

	if _, ok := r.URL.Query()["delete"]; ok {
		if err := fs.store.Delete(filename); err != nil {
			http.Error(w, "Delete failed", http.StatusInternalServerError)
			return
		}
		http.Redirect(w, r, "/", http.StatusSeeOther)
		return
	}

	f, err := fs.store.Download(filename)
	if err != nil {
		http.NotFound(w, r)
		return
	}
	defer f.Close()

	w.Header().Set("Content-Disposition", fmt.Sprintf("attachment; filename%q", filename))
	StreamFile(w, path.Join(fs.store.dir, filename), r)
}

func (fs *FileServer) metrics(w http.ResponseWriter, r *http.Request) {
	uploads, downloads := fs.store.Metrics()
	json.NewEncoder(w).Encode(map[string]int64{
		"uploads":   uploads,
		"downloads": downloads,
	})
}
