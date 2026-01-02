package main

import (
	"errors"
	"fmt"
	"io"
	"log"
	"net/http"
	"os"
	"path"
)

// Practice 1: Your PERFECT solution (minor polish)
func ReadLimitedBody(body io.ReadCloser, maxSize int64) ([]byte, error) {
	r := io.LimitReader(body, maxSize+1)
	defer body.Close()
	data, err := io.ReadAll(r)
	if err != nil {
		return nil, fmt.Errorf("failed to read body: %w", err)
	}
	if int64(len(data)) > maxSize {
		return nil, fmt.Errorf("request body too large (max %d bytes)", maxSize)
	}
	return data, nil
}

// Practice 2: Your EXCELLENT solution (production polish)
type ProgressReporter func(read, total int64)

func CopyWithProgress(dst io.Writer, src io.Reader, totalSize int64, report ProgressReporter) (int64, error) {
	const bufferSize = 32 * 1024
	buf := make([]byte, bufferSize)
	var totalRead int64

	for {
		nr, readErr := src.Read(buf)
		if nr > 0 {
			nw, writeErr := dst.Write(buf[:nr])
			totalRead += int64(nw)
			if report != nil {
				report(totalRead, totalSize)
			}
			if writeErr != nil {
				return totalRead, writeErr
			}
			if nw != nr {
				return totalRead, io.ErrShortWrite
			}
		}
		if readErr != nil {
			if errors.Is(readErr, io.EOF) {
				break
			}
			return totalRead, readErr
		}
	}
	return totalRead, nil
}

// Practice 3: LimitedTeeReader for safe logging
type limitedTeeReader struct {
	r    io.Reader
	w    io.Writer
	max  int64
	left int64
}

func LimitedTeeReader(r io.Reader, w io.Writer, maxLogBytes int64) io.Reader {
	return &limitedTeeReader{
		r:    r,
		w:    w,
		max:  maxLogBytes,
		left: maxLogBytes,
	}
}

func (l *limitedTeeReader) Read(p []byte) (n int, err error) {
	n, err = l.r.Read(p)
	if n == 0 {
		return n, err
	}

	if l.left > 0 {
		toTee := n
		if int64(toTee) > l.left {
			toTee = int(l.left)
		}
		_, teeErr := l.w.Write(p[:toTee])
		if teeErr != nil {
			log.Printf("tee write failed: %v", teeErr)
		}
		l.left -= int64(toTee)
	}
	return n, err
}

// New: Production Helper - Streaming response with range support
func StreamFile(w http.ResponseWriter, filePath string, r *http.Request) error {
	file, err := os.Open(filePath)
	if err != nil {
		return fmt.Errorf("open file: %w", err)
	}
	defer file.Close()

	stat, err := file.Stat()
	if err != nil {
		return fmt.Errorf("stat file: %w", err)
	}

	http.ServeContent(w, r, path.Base(filePath), stat.ModTime(), file)
	return nil
}
