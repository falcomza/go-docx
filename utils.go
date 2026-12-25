package godocx

import (
	"archive/zip"
	"errors"
	"fmt"
	"io"
	"io/fs"
	"math/rand/v2"
	"os"
	"path/filepath"
	"runtime"
	"strings"
)

// Extraction limits guard against zip bombs in untrusted documents. They are
// variables only so that tests can lower them.
var (
	// maxExtractedFileSize is the largest a single decompressed zip entry may be.
	maxExtractedFileSize int64 = 256 << 20 // 256 MiB

	// maxTotalExtractedSize is the largest a whole package may be once decompressed.
	maxTotalExtractedSize int64 = 1 << 30 // 1 GiB

	// maxZipEntries is the largest number of entries a package may contain.
	maxZipEntries = 10_000
)

// resolvePartTarget resolves a relationship target to a file inside the extracted
// package. Targets come from the document and are untrusted: one such as
// "../../../other.xlsx" must not reach files outside the package directory.
// Targets starting with "/" are relative to the package root; all others are
// relative to sourceDir, the directory of the part that owns the relationship.
func resolvePartTarget(packageDir, sourceDir, target string) (string, error) {
	base := sourceDir
	if strings.HasPrefix(target, "/") {
		base = packageDir
	}
	resolved := filepath.Join(base, filepath.FromSlash(target))
	rel, err := filepath.Rel(packageDir, resolved)
	if err != nil || !filepath.IsLocal(rel) {
		return "", fmt.Errorf("relationship target %q is outside the document package", target)
	}
	return resolved, nil
}

func extractZip(zipPath, destDir string) error {
	r, err := zip.OpenReader(zipPath)
	if err != nil {
		return fmt.Errorf("open zip: %w", err)
	}
	defer r.Close()

	if len(r.File) > maxZipEntries {
		return fmt.Errorf("zip has %d entries, maximum allowed is %d", len(r.File), maxZipEntries)
	}
	remaining := maxTotalExtractedSize

	for _, f := range r.File {
		name := filepath.FromSlash(strings.TrimLeft(f.Name, "/"))
		if name == "" {
			continue
		}

		// Zip Slip protection. IsLocal also rejects names that are special on
		// Windows, such as drive letters, "file:stream" and reserved devices.
		if !filepath.IsLocal(name) {
			return fmt.Errorf("zip entry %s escapes target directory", f.Name)
		}
		target := filepath.Join(destDir, name)

		if f.FileInfo().IsDir() {
			if err := os.MkdirAll(target, 0755); err != nil {
				return fmt.Errorf("create dir %s: %w", target, err)
			}
			continue
		}

		if err := os.MkdirAll(filepath.Dir(target), 0755); err != nil {
			return fmt.Errorf("create parent dir for %s: %w", target, err)
		}

		rc, err := f.Open()
		if err != nil {
			return fmt.Errorf("open zip entry %s: %w", f.Name, err)
		}

		out, err := os.Create(target)
		if err != nil {
			rc.Close()
			return fmt.Errorf("create file %s: %w", target, err)
		}

		// Limit decompressed size to guard against zip-bomb payloads.
		limit := min(maxExtractedFileSize, remaining)
		lr := io.LimitReader(rc, limit+1)
		n, copyErr := io.Copy(out, lr)
		if copyErr != nil {
			out.Close()
			rc.Close()
			return fmt.Errorf("copy zip entry %s: %w", f.Name, copyErr)
		}
		if n > limit {
			out.Close()
			rc.Close()
			if limit < maxExtractedFileSize {
				return fmt.Errorf("zip contents exceed maximum total size (%d bytes)", maxTotalExtractedSize)
			}
			return fmt.Errorf("zip entry %s exceeds maximum allowed size (%d bytes)", f.Name, maxExtractedFileSize)
		}
		remaining -= n

		if err := out.Close(); err != nil {
			rc.Close()
			return fmt.Errorf("close file %s: %w", target, err)
		}

		if err := rc.Close(); err != nil {
			return fmt.Errorf("close zip entry %s: %w", f.Name, err)
		}
	}

	return nil
}

// createZipFromDir writes a zip archive of sourceDir to outZipPath. An existing
// file is replaced only after the archive has been written completely.
func createZipFromDir(sourceDir, outZipPath string) (err error) {
	perm := os.FileMode(0o666) // reduced by the umask, as with os.Create
	existing, statErr := os.Stat(outZipPath)
	if statErr == nil {
		// Fail early, as os.Create would, if the file is read-only or locked.
		f, err := os.OpenFile(outZipPath, os.O_WRONLY, 0)
		if err != nil {
			return fmt.Errorf("create output zip: %w", err)
		}
		if !existing.Mode().IsRegular() { // a device or pipe cannot be replaced
			if err := writeZipFromDir(sourceDir, f); err != nil {
				f.Close()
				return err
			}
			return f.Close()
		}
		if err := f.Close(); err != nil {
			return fmt.Errorf("create output zip: %w", err)
		}
		// Replace the file a symbolic link points to, not the link itself.
		if resolved, err := filepath.EvalSymlinks(outZipPath); err == nil {
			outZipPath = resolved
		}
		perm = existing.Mode().Perm()
	}

	out, err := createSiblingTemp(outZipPath, perm)
	if err != nil {
		return fmt.Errorf("create output zip: %w", err)
	}
	defer func() {
		if err != nil {
			out.Close()
			os.Remove(out.Name())
		}
	}()

	if statErr == nil {
		if err := out.Chmod(perm); err != nil && runtime.GOOS != "windows" {
			return fmt.Errorf("set output zip permissions: %w", err)
		}
	}
	if err := writeZipFromDir(sourceDir, out); err != nil {
		return err
	}
	if err := out.Sync(); err != nil {
		return fmt.Errorf("flush output zip: %w", err)
	}
	if err := out.Close(); err != nil {
		return fmt.Errorf("close output zip: %w", err)
	}
	if err := os.Rename(out.Name(), outZipPath); err != nil {
		return fmt.Errorf("replace output zip: %w", err)
	}
	return nil
}

// createSiblingTemp creates a new, uniquely named file next to path. Unlike
// os.CreateTemp it honours perm and the umask.
func createSiblingTemp(path string, perm os.FileMode) (*os.File, error) {
	for {
		name := filepath.Join(filepath.Dir(path), fmt.Sprintf(".docx-save-%016x.tmp", rand.Uint64()))
		f, err := os.OpenFile(name, os.O_WRONLY|os.O_CREATE|os.O_EXCL, perm)
		if !errors.Is(err, fs.ErrExist) {
			return f, err
		}
	}
}

// writeZipFromDir writes a zip archive of sourceDir to the given writer.
func writeZipFromDir(sourceDir string, w io.Writer) error {
	zw := zip.NewWriter(w)

	walkErr := filepath.WalkDir(sourceDir, func(path string, d fs.DirEntry, walkErr error) error {
		if walkErr != nil {
			return walkErr
		}
		if path == sourceDir || d.IsDir() {
			return nil
		}

		rel, err := filepath.Rel(sourceDir, path)
		if err != nil {
			return fmt.Errorf("relative path for %s: %w", path, err)
		}

		zipPath := filepath.ToSlash(rel)
		ew, err := zw.Create(zipPath)
		if err != nil {
			return fmt.Errorf("create zip entry %s: %w", zipPath, err)
		}

		f, err := os.Open(path)
		if err != nil {
			return fmt.Errorf("open source file %s: %w", path, err)
		}

		if _, err := io.Copy(ew, f); err != nil {
			f.Close()
			return fmt.Errorf("write zip entry %s: %w", zipPath, err)
		}

		if err := f.Close(); err != nil {
			return fmt.Errorf("close source file %s: %w", path, err)
		}

		return nil
	})
	if walkErr != nil {
		zw.Close()
		return walkErr
	}

	if err := zw.Close(); err != nil {
		return fmt.Errorf("close zip writer: %w", err)
	}

	return nil
}
