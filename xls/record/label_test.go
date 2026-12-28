package record

import "testing"

func TestLabelBIFF8GetString(t *testing.T) {
	for _, tt := range []struct {
		name string
		data []byte
		want string
	}{
		{"compressed", []byte("\x19\x00\x00Hinterf\xfcllmaterial \xd8 6 mm"), "Hinterfüllmaterial Ø 6 mm"},
		{"uncompressed", []byte{2, 0, 1, 0x16, 0x04, 0xd8, 0}, "ЖØ"},
	} {
		t.Run(tt.name, func(t *testing.T) {
			var label LabelBIFF8
			label.Read(append(make([]byte, 6), tt.data...))
			if got := label.GetString(); got != tt.want {
				t.Errorf("GetString() = %q, want %q", got, tt.want)
			}
		})
	}
}
