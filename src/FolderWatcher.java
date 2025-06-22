import java.util.logging.*;
import java.io.IOException;
import java.nio.file.*;
import java.io.File;

// This class is responsible for watching a folder and processing new Excel files as they appear
public class FolderWatcher {

    // Define the directory to watch. This uses the user's home directory and appends "watch_folder" to it.
    // File.separator ensures compatibility across Windows, Mac, and Linux.
    private static final String WATCH_DIR = System.getProperty("user.home") + File.separator + "watch_folder";

    // Logger object to log messages, warnings, and errors
    private static final Logger LOGGER = Logger.getLogger(FolderWatcher.class.getName());

    // Main method - program starts here
    public static void main(String[] args) {
        try {
            // Convert the watch directory path string into a Path object
            Path path = Paths.get(WATCH_DIR);

            // Check if the folder exists. If it doesn't, create it.
            if (!Files.exists(path)) {
                Files.createDirectories(path);
            }

            // Create a WatchService object used to monitor file system events (like new files being added)
            WatchService watchService = FileSystems.getDefault().newWatchService();

            // Register the watch folder with the WatchService for "file created" and "file saved" events
            path.register(watchService, StandardWatchEventKinds.ENTRY_CREATE, StandardWatchEventKinds.ENTRY_MODIFY); //File-level detection only

            // Log that the folder is being watched
            LOGGER.info("Watching directory: " + WATCH_DIR);

            // Infinite loop to keep watching the folder
            while (true) {
                //A WatchKey signals that events happened, and it holds a list of those events in case multiple files were created/saved at once
                WatchKey key = watchService.take(); //call method take() to wait until an event happens (a file is created or modified)

                //Loop through all occurred events by polling them from that Watchkey
                for (WatchEvent<?> event : key.pollEvents()) { //? - placeholder
                    // Get the kind of event (create, delete, modify) to check what kind of event
                    WatchEvent.Kind<?> kind = event.kind();

                    // if a file was created or modified (saved) - start the processing
                    if (kind == StandardWatchEventKinds.ENTRY_CREATE || kind == StandardWatchEventKinds.ENTRY_MODIFY) {
                        // Get the full path of the new file that triggered the event
                        Path filePath = path.resolve((Path) event.context());

                        // Check if the file is an Excel file (.xls or .xlsx)
                        if (filePath.toString().endsWith(".xls") || filePath.toString().endsWith(".xlsx"))
                            // && !filePath.getFileName().toString().startsWith("~$"))
                        {
                            // Log and process the Excel file using a separate class
                            LOGGER.info("Processing new file: " + filePath);

                            long fileModifiedTime = Files.getLastModifiedTime(filePath).toMillis();
                            long startTime = System.currentTimeMillis(); // time after file save detected = that's when processing starts
                            //this where the filepath is passed to ExcelProcessor for processing

                            var processed_row_count = ExcelProcessor.processFile(filePath.toString()); // var - local variable type inference keyboard, compiler infers the type of a variable based on the value assigned to it (integer here) for flexibility and cleaner code

                            long endTime = System.currentTimeMillis();

                            long duration = endTime- startTime;
                            //long realTimeSyncDelay = endTime - fileModifiedTime;

                            if (duration < 1000) duration = 1000; // = if less than 1 second, prevented division by zero
                            LOGGER.info("duration/latency: " + duration/1000 + " second(s)") ;

                            //LOGGER.info("real-time synchronisation delay (file save to DB sync): " + realTimeSyncDelay/1000 + " s");

                            //get the number of rows
                            LOGGER.info("efficiency/throughput/processed rows per second: " + processed_row_count/(duration/1000) + " row(s) per second") ;
                            // + ((double)processed_row_count) / (duration/1000.0)) + " rows per second");
                        } else {
                            // If it's not an Excel file, log a warning and skip it
                            LOGGER.warning("Ignoring non-Excel file: " + filePath);
                        }
                    }
                }

                // Reset the key to be ready for the next set of events
                key.reset();
            }
        } catch (IOException | InterruptedException e) {
            // If there's an error (e.g., folder can't be accessed), log it
            LOGGER.log(Level.SEVERE, "Error watching directory", e);
        }
    }
}
