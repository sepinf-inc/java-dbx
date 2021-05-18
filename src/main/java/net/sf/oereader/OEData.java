package net.sf.oereader;

import java.io.File;
import java.io.IOException;
import java.io.RandomAccessFile;

public class OEData {

	public long length;

	private RandomAccessFile raf;

	public OEData(File file) throws IOException {
		length = file.length();
		raf = new RandomAccessFile(file, "r");
	}

	public byte get(int i) {

		if (i < 0)
			i = 0;
		else if (i >= length)
			i = (int) length - 1;

        try {
            raf.seek(i);
            return raf.readByte();

        } catch (IOException e) {
            return 0;
        }

	}

	public byte[] get(int off, int len) {

		if (off < 0)
			off = 0;
		else if (off >= length)
			off = (int) length - 1;
		if (off + len > length)
			len = (int) length - off;

		byte[] result = new byte[len];

        try {
            raf.seek(off);
            int i, start = 0;
            do {
                i = raf.read(result, start, len - start);
                start += i;
            } while (i != -1 && start < len);

            return result;

        } catch (IOException e) {
            return new byte[0];
        }

	}

	public void close() throws IOException {
		raf.close();
	}

}
