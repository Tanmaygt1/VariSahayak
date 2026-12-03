package com.varisahayak.core.di

import com.varisahayak.core.common.DispatcherProvider
import com.varisahayak.core.walkie.DisabledWalkieController
import com.varisahayak.core.walkie.LiveKitWalkieController
import com.varisahayak.core.walkie.RadioFeature
import com.varisahayak.core.walkie.WalkieController
import dagger.Module
import dagger.Provides
import dagger.hilt.InstallIn
import dagger.hilt.components.SingletonComponent
import kotlinx.coroutines.CoroutineScope
import kotlinx.coroutines.SupervisorJob
import javax.inject.Provider
import javax.inject.Qualifier
import javax.inject.Singleton

/**
 * A scope that outlives any screen.
 *
 * The radio channel is not owned by a composable: a responder navigating from the map to
 * an incident must not drop off the net mid-transmission.
 */
@Qualifier
@Retention(AnnotationRetention.BINARY)
annotation class ApplicationScope

@Module
@InstallIn(SingletonComponent::class)
object WalkieProvidesModule {

    /**
     * SupervisorJob so a failure in one long-lived subscriber cannot tear down the others
     * that share this scope.
     */
    @Provides
    @Singleton
    @ApplicationScope
    fun provideApplicationScope(dispatchers: DispatcherProvider): CoroutineScope =
        CoroutineScope(SupervisorJob() + dispatchers.default)

    /**
     * The radio transport. While [RadioFeature.ENABLED] is off, the disabled controller is
     * bound and the LiveKit one is never created, so nothing reaches the token function.
     */
    @Provides
    @Singleton
    fun provideWalkieController(
        liveKit: Provider<LiveKitWalkieController>,
        disabled: DisabledWalkieController,
    ): WalkieController = if (RadioFeature.ENABLED) liveKit.get() else disabled
}
