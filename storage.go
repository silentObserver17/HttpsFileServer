// Concurrent Safe File Storage
package main

import (
	"fmt"
	"io"
	"os"
	"path"
	"path/filepath"
	"sort"
	"strings"
	"sync"
	"sync/atomic"
)

type Storage struct {
	dir     string
	mu      sync.RWMutex
	metrics struct {
		uploads   int64
		downloads int64
	}
}

func NewStorage(dir string) (*Storage, error) {
	if err := os.MkdirAll(dir, 0755); err != nil {
		return nil, fmt.Errorf("created dir %s:%w", dir, err)
	}

	return &Storage{dir: dir}, nil
}

func (s *Storage) ListFiles() ([]string, error) {
	s.mu.RLock()
	defer s.mu.RUnlock()

	files, err := filepath.Glob(path.Join(s.dir, "*"))
	if err != nil {
		return nil, err
	}

	sort.Strings(files)
	filenames := make([]string, len(files))

	for i, f := range files {
		filenames[i] = filepath.Base(f)
	}

	return filenames, err
}

func (s *Storage) Upload(filename string, r io.Reader, size int64, progress ProgressReporter) error {
	s.mu.Lock()
	defer s.mu.Unlock()

	fmt.Printf("DEBUG: Upload called with filename: '%s'\n", filename)
	filepath := filepath.Join(s.dir, path.Base(filename))
	if strings.ContainsAny(filename, "/\\") {
		return fmt.Errorf("invalid filename: %s", filename)
	}

	f, err := os.Create(filepath)
	if err != nil {
		return fmt.Errorf("create file: %w", err)
	}

	defer f.Close()

	atomic.AddInt64(&s.metrics.uploads, 1)
	_, err = CopyWithProgress(f, r, size, progress)
	return err
}

func (s *Storage) Download(filename string) (io.ReadCloser, error) {
	s.mu.RLock()
	defer s.mu.RUnlock()

	atomic.AddInt64(&s.metrics.downloads, 1)
	filepath := filepath.Join(s.dir, filepath.Base(filename))
	return os.Open(filepath)
}

func (s *Storage) Delete(filename string) error {
	s.mu.Lock()
	defer s.mu.Unlock()

	filepath := filepath.Join(s.dir, filepath.Base(filename))
	if err := os.Remove(filepath); err != nil {
		return fmt.Errorf("delete %s:%w", filename, err)
	}
	return nil
}

func (s *Storage) Metrics() (uploads, downloads int64) {
	return atomic.LoadInt64(&s.metrics.uploads), atomic.LoadInt64(&s.metrics.downloads)
}
