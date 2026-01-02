package main

import (
	"context"
    "log"
    "net/http"
    "os"
    "os/signal"
    "syscall"
    "time"
)

func main(){
	store, err := NewStorage("./files")
	if err != nil {
		log.Fatal(err)
	}
	
	server := NewFileServer(store)
	
	mux := http.NewServeMux()
	mux.HandleFunc("/", server.ListFiles)
	mux.HandleFunc("/files", func(w http.ResponseWriter, r *http.Request){
		if r.Method == "POST" {
			server.UploadFile(w,r)
		}else{
			http.Redirect(w,r,"/",http.	StatusSeeOther)
		}
	})
	mux.HandleFunc("/files/", server.DownloadFiles)
    mux.HandleFunc("/metrics", server.metrics)
	
	h := server.loggingMiddleware(mux)
	
	srv := &http.Server{
		Addr : ":8080",
		Handler: h,
		ReadTimeout: 10 * time.Second,
		WriteTimeout: 300 * time.Second,
		IdleTimeout: 30 * time.Second,	
	}
	
	go func(){
		log.Println("Server starting on :8080 (files in ./files)")
        if err := srv.ListenAndServe(); err != nil && err != http.ErrServerClosed {
            log.Fatal(err)
        }
	}()
	
	quit := make(chan os.Signal, 1)
	signal.Notify(quit, syscall.SIGINT, syscall.SIGTERM)
	<- quit
	log.Println("Shutting Down...")
	
	ctx, cancel := context.WithTimeout(context.Background(), 30*time.Second)
    defer cancel()
    if err := srv.Shutdown(ctx); err != nil {
        log.Fatal("Shutdown error:", err)
    }
    log.Println("Graceful shutdown complete")
}







