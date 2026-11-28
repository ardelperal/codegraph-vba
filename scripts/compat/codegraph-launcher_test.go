package main

import (
	"errors"
	"os"
	"path/filepath"
	"runtime"
	"strings"
	"testing"
	"time"
)

func writeShim(t *testing.T, path string) string {
	t.Helper()
	if err := os.MkdirAll(filepath.Dir(path), 0o755); err != nil {
		t.Fatal(err)
	}
	if err := os.WriteFile(path, []byte("// stub\n"), 0o644); err != nil {
		t.Fatal(err)
	}
	real, err := filepath.EvalSymlinks(path)
	if err != nil {
		t.Fatal(err)
	}
	return real
}

func shimUnder(root string) string {
	return filepath.Join(root, "@aroman22", "codegraph-vba", "npm-shim.js")
}

// sleepingNpm writes a stub `npm` that sleeps far longer than any test timeout.
// On Windows it is a .cmd whose grandchild (ping) inherits stdout, mirroring
// npm.cmd -> cmd.exe -> node.
func sleepingNpm(t *testing.T) string {
	t.Helper()
	dir := t.TempDir()
	if runtime.GOOS == "windows" {
		p := filepath.Join(dir, "npm.cmd")
		if err := os.WriteFile(p, []byte("@echo off\r\nping -n 30 127.0.0.1\r\n"), 0o755); err != nil {
			t.Fatal(err)
		}
		return p
	}
	p := filepath.Join(dir, "npm")
	if err := os.WriteFile(p, []byte("#!/bin/sh\nsleep 30\n"), 0o755); err != nil {
		t.Fatal(err)
	}
	return p
}

func TestRelativeOverrideIsRejected(t *testing.T) {
	_, err := shimLookup{home: t.TempDir(), override: filepath.Join("rel", "npm-shim.js")}.find()
	if err == nil || !strings.Contains(err.Error(), "CODEGRAPH_NPM_SHIM must be an absolute path") {
		t.Fatalf("expected absolute-path error, got %v", err)
	}
}

func TestAbsoluteOverrideResolvesSymlinks(t *testing.T) {
	dir := t.TempDir()
	real := writeShim(t, filepath.Join(dir, "real", "npm-shim.js"))
	link := filepath.Join(dir, "link.js")
	if err := os.Symlink(real, link); err != nil {
		t.Skipf("symlink creation not permitted here: %v", err)
	}
	got, err := shimLookup{home: dir, override: link}.find()
	if err != nil {
		t.Fatal(err)
	}
	if got != real {
		t.Fatalf("got %q, want resolved target %q", got, real)
	}
}

func TestMissingAbsoluteOverrideIsAnError(t *testing.T) {
	dir := t.TempDir()
	_, err := shimLookup{home: dir, override: filepath.Join(dir, "missing.js")}.find()
	if err == nil || !strings.Contains(err.Error(), "CODEGRAPH_NPM_SHIM=") {
		t.Fatalf("expected override error, got %v", err)
	}
}

func TestNpmRootWinsOverStaleCandidate(t *testing.T) {
	home := t.TempDir()
	writeShim(t, shimUnder(filepath.Join(home, "node_modules"))) // stale install
	globalRoot := t.TempDir()
	want := writeShim(t, shimUnder(globalRoot))
	got, err := shimLookup{home: home, npmRoot: func() (string, error) { return globalRoot, nil }}.find()
	if err != nil {
		t.Fatal(err)
	}
	if got != want {
		t.Fatalf("got %q, want npm root -g shim %q", got, want)
	}
}

func TestNpmRootErrorFallsThroughToCandidates(t *testing.T) {
	home := t.TempDir()
	want := writeShim(t, shimUnder(filepath.Join(home, "AppData", "Roaming", "npm", "node_modules")))
	got, err := shimLookup{home: home, npmRoot: func() (string, error) { return "", errors.New("boom") }}.find()
	if err != nil {
		t.Fatal(err)
	}
	if got != want {
		t.Fatalf("got %q, want %q", got, want)
	}
}

func TestSleepingNpmTimesOutWithoutHanging(t *testing.T) {
	npm := sleepingNpm(t)
	start := time.Now()
	_, err := npmRootVia(npm, 300*time.Millisecond)
	elapsed := time.Since(start)
	if err == nil || !strings.Contains(err.Error(), "timed out") {
		t.Fatalf("expected timeout error, got %v", err)
	}
	if elapsed > 5*time.Second {
		t.Fatalf("npmRootVia hung for %s", elapsed)
	}
}

func TestNpmTimeoutFallsThroughToCandidates(t *testing.T) {
	npm := sleepingNpm(t)
	home := t.TempDir()
	want := writeShim(t, shimUnder(filepath.Join(home, "node_modules")))
	start := time.Now()
	got, err := shimLookup{home: home, npmRoot: func() (string, error) { return npmRootVia(npm, 300*time.Millisecond) }}.find()
	if err != nil {
		t.Fatal(err)
	}
	if got != want {
		t.Fatalf("got %q, want %q", got, want)
	}
	if elapsed := time.Since(start); elapsed > 5*time.Second {
		t.Fatalf("lookup hung for %s", elapsed)
	}
}
